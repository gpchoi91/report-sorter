import type * as ExcelJSType from 'exceljs';
import {
  IStudent,
  IStudentRef,
  MAX_CLASS,
  classKey,
  classifyPath,
  findClassOnly,
  findClasses,
  findStudentByName,
  findStudentRefs,
  lookupStudent,
  pad2,
  withoutExample
} from './classify';
import { toArrayBuffer } from './graph';
import { sameStudentName, studentNameKey, studentNameKeys } from './studentName';
import { loadJSZip } from './zip';

type Workbook = ExcelJSType.Workbook;
type Worksheet = ExcelJSType.Worksheet;

export interface IRowHit {
  row: number;
  grade: number;
  cls: number;
  student?: IStudent | IStudentRef;
  /** 학번과 이름 칸이 서로 다른 학생 */
  clash?: boolean;
  /** 학생 명단에 없는 학번 */
  unknown?: boolean;
  /** 두 단으로 만든 표에서 같은 줄 오른쪽 단의 같은 반 학생(R7B-5) */
  also?: (IStudent | IStudentRef)[];
}

export interface ISheetAnalysis {
  name: string;
  /** rows: 한 행에 한 학생, sheet: 시트 전체가 한 학생(반), unknown: 판별 실패 */
  mode: 'rows' | 'sheet' | 'unknown';
  headerRow: number; // 1-based, 0이면 머리글 없음
  columns: { index: number; title: string }[];
  /** 사용자가 고른 학번 열(1-based). 0이면 자동 */
  chosenCol: number;
  hits: IRowHit[];
  unassignedRows: number[];
  /** 학번과 이름이 서로 다른 학생인 행. 열을 직접 고르지 않았으면 반을 정하지 않는다(unassignedRows에도 들어 있음) */
  clashRows?: number[];
  /** 학생 명단에 없는 학번이 적힌 행(반은 학번대로) */
  unknownRows?: number[];
  sheetClass?: { grade: number; cls: number; student?: IStudent | IStudentRef };
  /** 한 시트에 반별 표가 이어진 모양(rows): 반마다 옮길 행(제목·머리글 포함, 원본 순서). 있으면 headerRow·hits 대신 이 행들로 나눈다 */
  blocks?: { grade: number; cls: number; rows: number[] }[];
  /** 반을 정하지 않은 까닭(unknown일 때 화면에 그대로 보임) */
  why?: string;
  /** 여러 반 표가 섞인 시트(파일 이름의 반으로도 통째로 보내지 않음) */
  mixed?: boolean;
  /** 이름을 그 반 명단에서 찾지 못해 학생을 적지 않은 행(번호만으로는 순번일 수 있음). 반은 제목·학급 칸대로 */
  namelessRows?: number[];
  /** 이름이 같은 학생이 여럿인데 어느 반인지 알 수 없어 정하지 못한 행(unassignedRows에도 들어 있음, R7B-3) */
  twinRows?: number[];
  /** 두 단으로 만든 표에서 오른쪽 단 학생을 확인하지 못해 적지 않은 행(R7B-5) */
  rightRows?: number[];
}

export interface IWorkbookAnalysis {
  fileName: string;
  /** 파일·폴더 이름에 적힌 한 반(열을 직접 골라 다시 나눌 때도 씀) */
  named?: { grade: number; cls: number };
  sheets: ISheetAnalysis[];
}

export interface ISplitOutput {
  grade: number;
  cls: number;
  fileName: string;
  data: ArrayBuffer;
  students: (IStudent | IStudentRef)[];
}

let excelPromise: Promise<typeof ExcelJSType> | undefined;
export async function loadExcelJS(): Promise<typeof ExcelJSType> {
  if (!excelPromise) {
    excelPromise = import(/* webpackChunkName: 'exceljs' */ 'exceljs').then(
      (m) => ((m as unknown as { default?: typeof ExcelJSType }).default || m) as typeof ExcelJSType
    );
  }
  return excelPromise;
}

export async function loadWorkbook(fileName: string, data: ArrayBuffer, keep?: (sheetName: string) => boolean): Promise<Workbook> {
  if (/\.xls$/i.test(fileName)) {
    throw new Error('예전 엑셀 형식(.xls)은 나눌 수 없습니다. 엑셀에서 .xlsx로 다시 저장해 올려 주세요.');
  }
  const ExcelJS = await loadExcelJS();
  if (keep) {
    // 필요한 시트만 남겨 해석 시간을 줄인다(실패하면 통째로 읽는다)
    try {
      const small = await dropOffMarks(await keepSheets(data, keep));
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(small);
      return wb;
    } catch {
      /* 아래에서 통째로 */
    }
  }
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(await dropOffMarks(data));
  return wb;
}

/** 글자 모양을 '끔'이라고 적은 표시(<strike val="0"/> 등). 표시가 없는 것과 뜻이 같다 */
const OFF_MARK = /<(b|i|strike|outline|shadow|condense|extend)\s+val\s*=\s*(["'])(?:0|false)\2\s*(?:\/>|>\s*<\/\1\s*>)/g;

/** XML 글에서 '끔' 표시만 뺀다(켬 표시 <strike/>·val="1"은 그대로) */
export const withoutOffMarks = (xml: string): string => xml.replace(OFF_MARK, '');

/**
 * ExcelJS(4.4.0)는 글꼴의 <strike val="0"/>(취소선 끔)도 켬으로 읽어, 반별로 나눈 파일의 모든 글자에
 * 취소선·굵게·기울임이 생겼다(2026-12-22, 보고서 사이트에서 내려받은 엑셀). 읽기 전에 '끔' 표시를 뺀다.
 * 글꼴이 적히는 곳(styles.xml)과 칸 안의 일부 글자 서식(sharedStrings.xml)만 본다.
 * 표시가 없거나 zip으로 열리지 않으면(암호·깨진 파일 등) 받은 그대로 돌려준다.
 */
export async function dropOffMarks(data: ArrayBuffer): Promise<ArrayBuffer> {
  try {
    const JSZip = await loadJSZip();
    const zip = await JSZip.loadAsync(data);
    let changed = false;
    for (const path of ['xl/styles.xml', 'xl/sharedStrings.xml']) {
      const f = zip.file(path);
      if (!f) continue;
      const xml = await f.async('string');
      const next = withoutOffMarks(xml);
      if (next === xml) continue;
      zip.file(path, next);
      changed = true;
    }
    return changed ? await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' }) : data;
  } catch {
    return data;
  }
}

/** UTF-16LE 'EncryptedPackage'(암호 걸린 엑셀 안에만 있는 이름)가 들어 있는지 */
function hasEncryptedPackage(data: ArrayBuffer): boolean {
  const u = new Uint8Array(data, 0, Math.min(data.byteLength, 1 << 20));
  const key = 'EncryptedPackage';
  outer: for (let i = 0; i + key.length * 2 <= u.length; i++) {
    for (let k = 0; k < key.length; k++) {
      if (u[i + k * 2] !== key.charCodeAt(k) || u[i + k * 2 + 1] !== 0) continue outer;
    }
    return true;
  }
  return false;
}

/**
 * 엑셀을 열지 못했을 때 파일 앞부분으로 까닭을 짐작해 알려 준다(확실할 때만 단정).
 * - .xls: 예전 형식이라 나누지 못함
 * - .xlsx인데 OLE(D0 CF 11 E0)로 시작: 안에 EncryptedPackage가 있으면 암호 파일, 없으면 이름만 바꾼 .xls 등
 * - zip(PK)도 아님: 엑셀 파일이 아님
 */
export function excelOpenProblem(fileName: string, data: ArrayBuffer): string {
  if (/\.xls$/i.test(fileName)) {
    return '예전 엑셀 형식(.xls)이라 반별로 나눌 수 없습니다. 엑셀에서 [파일 › 다른 이름으로 저장]으로 .xlsx로 저장해 다시 올려 주세요.';
  }
  const b = new Uint8Array(data, 0, Math.min(4, data.byteLength));
  if (b.length === 4 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0) {
    return hasEncryptedPackage(data)
      ? '열 때 암호를 묻는 파일이라 내용을 읽지 못했습니다. 엑셀에서 열어 [파일 › 정보 › 통합 문서 보호 › 암호 설정]에서 암호를 지우고 저장한 뒤 다시 올려 주세요.'
      : '예전 형식이거나 보호가 걸린 파일이라 내용을 읽지 못했습니다. 엑셀에서 열어 [파일 › 다른 이름으로 저장]으로 .xlsx로 저장해 다시 올려 주세요.';
  }
  if (!(b.length >= 2 && b[0] === 0x50 && b[1] === 0x4b)) {
    return '엑셀 파일이 아닌 것 같아 내용을 읽지 못했습니다. 엑셀에서 열리는지 확인해 주세요.';
  }
  return '엑셀 내용을 읽지 못했습니다. 엑셀에서 열어 [파일 › 다른 이름으로 저장]으로 .xlsx로 저장해 다시 올려 주세요.';
}

const unxml = (v: string): string =>
  v.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
const attr = (tag: string, name: string): string | undefined => {
  const m = tag.match(/\s([A-Za-z:]+)="([^"]*)"/g) || [];
  for (const a of m) {
    const eq = a.indexOf('=');
    if (a.slice(1, eq) === name) return a.slice(eq + 2, -1);
  }
  return undefined;
};

/** xlsx(zip)에서 keep이 거절한 시트를 빼고 다시 묶는다(압축 없이 묶어 다시 풀 때 빠름) */
export async function keepSheets(data: ArrayBuffer, keep: (sheetName: string) => boolean): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const zip = await JSZip.loadAsync(data);
  const wbFile = zip.file('xl/workbook.xml');
  const relFile = zip.file('xl/_rels/workbook.xml.rels');
  const ctFile = zip.file('[Content_Types].xml');
  if (!wbFile || !relFile || !ctFile) return data;
  let wb = await wbFile.async('string');
  let rels = await relFile.async('string');
  let ct = await ctFile.async('string');
  let removed = 0;
  for (const tag of wb.match(/<sheet\b[^>]*\/>/g) || []) {
    const name = attr(tag, 'name');
    const rid = attr(tag, 'r:id');
    if (name === undefined || !rid || keep(unxml(name))) continue;
    const rel = (rels.match(/<Relationship\b[^>]*\/>/g) || []).find((t) => attr(t, 'Id') === rid);
    if (!rel) continue;
    const target = attr(rel, 'Target') || '';
    const path = target.charAt(0) === '/' ? target.slice(1) : `xl/${target}`;
    wb = wb.replace(tag, '');
    rels = rels.replace(rel, '');
    zip.remove(path);
    zip.remove(path.replace(/worksheets\/([^/]+)$/, 'worksheets/_rels/$1.rels'));
    const ov = (ct.match(/<Override\b[^>]*\/>/g) || []).find((t) => attr(t, 'PartName') === `/${path}`);
    if (ov) ct = ct.replace(ov, '');
    removed++;
  }
  if (!removed) return data;
  // 이름 정의·계산 순서는 지운 시트를 가리킬 수 있어 뺀다(앱은 쓰지 않음)
  wb = wb.replace(/<definedNames>[\s\S]*?<\/definedNames>/, '');
  // 남은 시트 수보다 큰 '열려 있던 탭' 번호가 남으면 엑셀이 복구 창을 띄우므로 첫 시트로
  wb = wb.replace(/(<workbookView\b[^>]*?)\s(activeTab|firstSheet)="\d+"/g, '$1').replace(/(<workbookView\b[^>]*?)\s(activeTab|firstSheet)="\d+"/g, '$1');
  if (zip.file('xl/calcChain.xml')) {
    zip.remove('xl/calcChain.xml');
    rels = rels.replace(/<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*\/>/, '');
    ct = ct.replace(/<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
  }
  zip.file('xl/workbook.xml', wb);
  zip.file('xl/_rels/workbook.xml.rels', rels);
  zip.file('[Content_Types].xml', ct);
  return zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
}

/** 숨긴 시트인지('아주 숨김' 포함) */
export const isHiddenSheet = (ws: { state?: string }): boolean => ws.state === 'hidden' || ws.state === 'veryHidden';

/** 시트를 읽을 차례: 보이는 시트 먼저, 숨긴 시트(지난 학기·지난해 것일 수 있음)는 그다음 */
export const visibleFirst = <T extends { state?: string }>(list: T[]): T[] => list.filter((w) => !isHiddenSheet(w)).concat(list.filter(isHiddenSheet));

/** 시트를 셀 텍스트 2차원 배열로 (0-based) */
export function sheetToRows(ws: Worksheet): string[][] {
  const rows: string[][] = [];
  // columnCount는 부를 때마다 모든 줄을 훑으므로 한 번만 읽는다(8천 줄 시트에서 수십 초 걸림)
  const colCount = ws.columnCount;
  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const out: string[] = [];
    for (let c = 1; c <= Math.max(row.cellCount, colCount); c++) out.push(cellText(row.getCell(c).value).trim());
    rows.push(out);
  }
  return rows;
}

export function cellText(v: ExcelJSType.CellValue): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (v instanceof Date) return dateText(v);
    const o = v as unknown as Record<string, unknown>;
    if (Array.isArray(o.richText)) return (o.richText as { text: string }[]).map((t) => t.text).join('');
    // 링크 칸의 글자가 서식 있는 글자(richText)이거나 수식 결과면 한 번 더 푼다('[object Object]'가 되지 않게)
    if (o.text !== undefined) return o.text !== null && typeof o.text === 'object' ? cellText(o.text as ExcelJSType.CellValue) : String(o.text);
    if (o.result !== undefined) return o.result !== null && typeof o.result === 'object' ? cellText(o.result as ExcelJSType.CellValue) : String(o.result);
    if (o.hyperlink !== undefined) return String(o.hyperlink);
    return '';
  }
  return String(v);
}

/** 엑셀 날짜(UTC로 읽힘)를 2026-12-05 또는 2026-12-05 13:30 으로 */
export function dateText(d: Date): string {
  if (isNaN(d.getTime())) return '';
  const p0 = (n: number): string => (n < 10 ? `0${n}` : String(n));
  // 시간만 적힌 칸(엑셀은 1899-12-30 날짜로 읽음)
  if (d.getUTCFullYear() < 1900) return `${p0(d.getUTCHours())}:${p0(d.getUTCMinutes())}`;
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  const day = `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`;
  return d.getUTCHours() || d.getUTCMinutes() ? `${day} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}` : day;
}

const HEADER_HINT = /학번|학년|^반$|번호|이름|성명|이메일|메일|계정|응답자/;
/** 병합 칸 중 첫 칸이 아닌 칸(ExcelJS는 첫 칸 값을 그대로 돌려줌) */
const isMergedFollower = (c: ExcelJSType.Cell): boolean => !!(c.isMerged && c.master && c.master.address !== c.address);
const isFormula = (v: unknown): v is Record<string, unknown> =>
  !!v && typeof v === 'object' && ('formula' in (v as object) || 'sharedFormula' in (v as object));
/** 학생을 가리키는 칸(띄어쓰기 뺀 글): '10415', '1-4-15', '1학년4반15번 홍길동'. '2학년1반12월'·예시는 아님 */
const isStudentCell = (t: string): boolean => /^\d{5}$|^\d-\d{1,2}-\d{1,2}$/.test(t) || (/\d학년\d{1,2}반\d/.test(t) && findStudentRefs(t).length > 0);
/** 구글폼·Forms의 긴 질문('학번과 이름을 … 적어 주세요') */
const LONG_QUESTION = /(학번|이름|성명).*(적|쓰|입력|기입|기재|작성|주세요|주십시오|바랍니다)/;

/**
 * 머리글 행 찾기: 첫 15행에서 머리글 낱말(학번·이름…)이 든 첫 행.
 * 다만 칸이 하나뿐인 행('2학년 3반 독서 보고서' 같은 제목)은 건너뛰고, 그런 행밖에 없을 때만 쓴다
 */
export function pickHeaderRow(rows: string[][]): number {
  let fallback = 0;
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const cells = (rows[r] || []).map((t) => withoutExample(t || '').replace(/\s/g, '')).filter((t) => t);
    // '1학년1반4번 홍길동'·'10104'처럼 학생을 가리키는 칸이 있는 행은 자료 행이지 머리글이 아니다
    if (cells.some(isStudentCell)) continue;
    // 폼 응답은 첫 줄이 질문이다. 질문이 모두 길어도 학번·이름을 묻는 질문이 있으면 머리글(R7B-2). 바로 아래에 진짜 머리글이 있으면 안내 줄
    const form =
      !r &&
      cells.length > 1 &&
      !cells.some((t) => findStudentRefs(t).length > 0) &&
      !rows.slice(1, 4).some((x) => x.filter((t) => isNameHead(t || '') || /^(학번|번호|학년|반)$/.test((t || '').replace(/\s/g, ''))).length > 1);
    const hits = cells.filter((t) => (t.length <= 20 && HEADER_HINT.test(t)) || (form && LONG_QUESTION.test(t))).length;
    if (!hits) continue;
    // 칸이 둘 이상이거나, 한 칸이라도 '이름'·'학번'처럼 짧은 머리글 낱말이면 머리글
    if (cells.length >= 2 || cells[0].length <= 5) return r + 1;
    if (!fallback) fallback = r + 1;
  }
  return fallback;
}

function findHeader(ws: Worksheet): number {
  const rows: string[][] = [];
  const max = Math.min(ws.rowCount, 15);
  for (let r = 1; r <= max; r++) {
    const row: string[] = [];
    ws.getRow(r).eachCell((c) => {
      // 병합 칸은 ExcelJS가 칸마다 같은 값을 돌려주므로 첫 칸만 센다(병합 제목이 머리글로 잡히지 않게)
      if (isMergedFollower(c)) return;
      row.push(cellText(c.value));
    });
    rows.push(row);
  }
  return pickHeaderRow(rows);
}

function headerCols(ws: Worksheet, headerRow: number): { index: number; title: string }[] {
  if (!headerRow) return [];
  const out: { index: number; title: string }[] = [];
  ws.getRow(headerRow).eachCell((c, col) => {
    if (isMergedFollower(c)) return; // 가로 병합 머리글이 열 목록에 여러 번 나오지 않게
    const t = cellText(c.value).trim();
    if (t) out.push({ index: col, title: t });
  });
  return out;
}

const tight = (t: string): string => t.replace(/\s/g, '');

/** 학생 본인의 이름 칸 머리글만('짝 이름'·'책 이름' 같은 칸은 아님) */
const OWN_NAME_HEAD = /^((학생|본인|내)?(이름|성명|성함)|학생명)(\d*|[(（].*|[을를]?(적|쓰|입력).*)$/;

/** 이름 칸으로 볼 다른 머리글: '학생명'·'학생'·'참가자'·'대표 학생' 등 */
const STUDENT_HEAD = /^(학생|본인|조원|(참가|참여|신청|대표|발표|작성|응답|제출|수상|해당|대상)(학생|자))(이름|성명|성함|명)?(\d*|[(（].*)$/;
function isNameHead(title: string): boolean {
  const t = title.replace(/\s/g, '');
  return OWN_NAME_HEAD.test(t) || STUDENT_HEAD.test(t);
}

/** 다른 학생을 적는 칸의 머리글 */
const OTHER_PERSON = /짝|친구|상대|멘토|멘티|추천|교사|선생|담임|부모|보호자|작가|저자/;
/** 본인 칸이 따로 없을 때는 이 칸의 학생이 그 줄의 학생('멘토 이름 | 멘티 이름', '추천 학생 학번') */
const SUBJECT_PERSON = /학생|멘토|멘티/;
interface ICol {
  index: number;
  title: string;
}
/** 그 줄 학생 본인의 이름·학번 칸이 있는 표인지 */
const hasOwn = (cols: ICol[]): boolean => cols.some((c) => isNameHead(c.title) || (/학번/.test(c.title) && !OTHER_PERSON.test(c.title)));
/** 그 줄 학생 본인의 칸들. 없으면 다른 학생 칸 가운데 활동한 학생으로 볼 칸(R7B-4) */
function ownCols(cols: ICol[], re: RegExp): ICol[] {
  const at = cols.filter((c) => re.test(c.title.replace(/\s/g, '')));
  const own = at.filter((c) => !OTHER_PERSON.test(c.title));
  return own.length || hasOwn(cols) ? own : at.filter((c) => SUBJECT_PERSON.test(c.title));
}

/**
 * 이름 칸으로 그 줄의 학생을 list(전교 또는 한 반)에서 찾는다. 이름이 하나뿐일 때만 정한다.
 * 본인 이름 칸(이름·성명·학생명·참가자)이 먼저고, '책 이름' 같은 칸은 그 칸으로 알 수 없을 때만 본다('짝 이름'은 보지 않음).
 * 이름이 같은 학생이 여럿이면 다른 칸으로 넘어가지 않고 twins로 돌려준다. wide가 아니면 이름·성명이 든 머리글만
 */
function byNameCell(cols: ICol[], get: (c: number) => string, list: IStudent[], wide: boolean): { student?: IStudent; twins?: IStudent[] } {
  // '작성자(선생님) | 학생 이름'에서는 학생 이름 칸이 먼저, 그다음 이름·성명, 그 밖(작성자·학생·참가자). 같은 차례면 왼쪽부터(R9A-1)
  const rank = (c: ICol): number => (/^학생(이름|성명|성함|명)/.test(tight(c.title)) ? 0 : OWN_NAME_HEAD.test(tight(c.title)) ? 1 : 2);
  const heads = cols.filter((c) => isNameHead(c.title)).sort((a, b) => rank(a) - rank(b) || a.index - b.index);
  const other = ownCols(cols, /이름|성명/).filter((c) => heads.indexOf(c) < 0);
  for (const c of heads.concat(other)) {
    const text = get(c.index);
    const same = twinsOf(text, list);
    // '김  산'처럼 띄어 쓴 이름도 그 이름이 하나뿐이면 찾는다
    const student = findStudentByName(text, list) || (same.length === 1 ? same[0] : undefined);
    const twins = student ? [] : same;
    if (!student && twins.length < 2) {
      // 본인 이름 칸에 적힌 이름을 명단에서 못 찾으면 옆의 '팀장 이름'·오른쪽 단 학생으로 대신하지 않는다(R8A-1)
      if (text && heads.indexOf(c) >= 0) return {};
      continue;
    }
    if (!wide && !/이름|성명/.test(c.title.replace(/\s/g, ''))) return {};
    return student ? { student } : { twins };
  }
  return {};
}

/** 이름이 같은 학생들('7 김민준', '김민준(1반)'도) */
function twinsOf(text: string, list: IStudent[]): IStudent[] {
  const name = text.replace(/\s/g, '').replace(/^\d+번?|[(（].*$/g, '');
  return name.length > 1 ? list.filter((s) => sameStudentName(s, name)) : [];
}

/** 이름 칸의 글이 이 학번 학생이 아니라 명단의 다른 학생을 가리키는지(명단에 없는 이름·별명은 아님) */
function namesOther(name: string, ref: IStudentRef, roster: IStudent[]): boolean {
  const key = studentNameKey(name);
  if (!key) return false;
  const own = roster.filter((s) => s.grade === ref.grade && s.cls === ref.cls && s.num === ref.num);
  // 명단에 '한가람B'·'한가람(B)'로 나눠 적은 같은 이름 학생은 꼬리표 없이 적어도 그 학생(R8A-3)
  const bare = (k: string): string => k.replace(/^([가-힣]{2,})[(（]?[a-z][)）]?$/, '$1');
  if (own.some((s) => studentNameKeys(s).some((k) => key.indexOf(bare(k)) >= 0))) return false;
  return roster.some((s) => sameStudentName(s, name)) || !!findStudentByName(name, roster);
}

function lookup(roster: IStudent[], r: IStudentRef): IStudent | IStudentRef {
  // 같은 학번이 명단에 둘 이상이면(전학생 행이 남음) 이름을 붙이지 않는다
  return lookupStudent(roster, r).student;
}

/** 양식의 예시 줄('예) 10101 | 홍길동', '예시 | …'). 맨 앞 칸이나 학번·이름 칸에 적힌 것만 */
const SAMPLE = /^[(（[<※*]*\s*(?:(?:예시?|ex)\s*[:：)）\]>]|(?:작성|입력|기입)?\s*예시\s*(?:$|\d))/i;
function isSampleRow(ws: Worksheet, r: number, cols: ICol[]): boolean {
  let first = true;
  let sample = false;
  ws.getRow(r).eachCell((c, col) => {
    const t = cellText(c.value).trim();
    if (!t || isMergedFollower(c)) return;
    if (SAMPLE.test(t) && (first || cols.some((x) => x.index === col && (/학번/.test(x.title) || isNameHead(x.title))))) sample = true;
    first = false;
  });
  return sample;
}

/**
 * 한 행에서 학생을 찾는다. 다음 가운데 하나가 맞을 때만 그 학생이 낸 것으로 적는다(확실하지 않으면 undefined).
 * 1) 본인 학번 칸의 학번(이름 칸이 다른 학생이면 clash) 2) 학년·반·번호 칸 3) 줄에 적힌 학번이 모두 한 반
 * 4) 본인 이름 칸의 이름이 전교에 하나뿐. 이름이 같은 학생이 여럿이면 twins에 남기고 settleTwins가 반을 확인해 정한다
 * wide: 이름 칸을 '학생명'·'참가자' 같은 머리글까지 넓혀 본다. side: 두 단 표에서 볼 칸 범위(cols의 칸만 봄)
 */
function rowStudent(
  ws: Worksheet,
  r: number,
  cols: ICol[],
  chosenCol: number,
  roster: IStudent[],
  wide: boolean = false,
  twins?: { [row: number]: IStudent[] },
  side: boolean = false
): IRowHit | undefined {
  const row = ws.getRow(r);
  const get = (c: number): string => cellText(row.getCell(c).value).trim();
  /** 학번으로 찾은 행. 이름 칸이 다른 학생이거나 명단에 없는 학번이면 표시한다(파일 이름의 conflict·id-unknown과 같게) */
  const byRef = (ref: IStudentRef, idText: string = ''): IRowHit => {
    const own = cols.find((x) => x.index !== chosenCol && OWN_NAME_HEAD.test(x.title.replace(/\s/g, '')));
    const l = lookupStudent(roster, ref);
    const hit: IRowHit = { row: r, grade: ref.grade, cls: ref.cls, student: l.student };
    if ((own && namesOther(get(own.index), ref, roster)) || (idText && classifyPath(idText, roster).reason === 'conflict')) hit.clash = true;
    else if (roster.length && !l.known) hit.unknown = true;
    return hit;
  };

  if (chosenCol > 0) {
    const t = get(chosenCol);
    const refs = findStudentRefs(t);
    if (refs.length) return byRef(refs[0], t);
    const byName = findStudentByName(t, roster);
    if (byName) return { row: r, grade: byName.grade, cls: byName.cls, student: byName };
    const same = twinsOf(t, roster);
    if (twins && same.length > 1) twins[r] = same;
    return undefined;
  }

  const col = (re: RegExp): number => {
    const c = cols.find((x) => re.test(x.title.replace(/\s/g, '')));
    return c ? c.index : 0;
  };
  // 1) 학번 열
  const idCol = ownCols(cols, /학번/)[0];
  if (idCol) {
    const t = get(idCol.index);
    const refs = findStudentRefs(t);
    if (refs.length) return byRef(refs[0], t);
  }
  // 2) 학년·반(·번호) 열
  const gCol = col(/^학년$/);
  const cCol = col(/^반$/);
  // 학년 칸과 반 칸이 가로로 합쳐진 줄('1학기 소계', '3월')은 구분 줄이지 1학년 1반이 아니다(R11A-2)
  if (gCol && cCol && row.getCell(gCol).master !== row.getCell(cCol).master) {
    const g = parseInt(get(gCol), 10);
    const c = parseInt(get(cCol), 10);
    const nCol = col(/^번호$|^번$/);
    const n = nCol ? parseInt(get(nCol), 10) : NaN;
    if (g >= 1 && g <= 3 && c >= 1 && c <= MAX_CLASS) {
      if (n >= 1) return byRef({ grade: g, cls: c, num: n });
      // 번호가 없으면 그 반에서 이름으로 찾는다(R9A-2)
      const s = byNameCell(cols, get, roster.filter((x) => x.grade === g && x.cls === c), true).student;
      return { row: r, grade: g, cls: c, ...(s ? { student: s } : {}) };
    }
  }
  // 3) 행 전체 텍스트(이메일 26_10415@..., "[1학년 4반 15번]홍길동" 등)
  const texts: string[] = [];
  // 본인 칸이 있는 표의 '짝 학번'·'멘토 학번' 칸은 이 줄의 학생이 아니다(R7B-4)
  const others = hasOwn(cols) ? cols.filter((c) => OTHER_PERSON.test(c.title) && /학번|이름|성명/.test(c.title)) : [];
  row.eachCell((c, i) => {
    if (side ? cols.some((x) => x.index === i) : !others.some((x) => x.index === i)) texts.push(cellText(c.value));
  });
  const all = texts.join(' | ');
  // 띄어쓰기 구분·5자리 숫자(금액 등)로만 잡힌 학번은 명단에 있을 때만(U-20). 명단이 비었으면 예전처럼
  const weak = new Set<string>();
  const refs = findStudentRefs(all, weak).filter((x) => !roster.length || !weak.has(`${x.grade}-${x.cls}-${x.num}`) || lookupStudent(roster, x).known);
  const classes = new Set(refs.map((x) => classKey(x.grade, x.cls)));
  if (refs.length && classes.size === 1) return byRef(refs[0]);
  // 4) 이름 열로 명단 대조
  const who = byNameCell(cols, get, roster, wide);
  if (who.student) return { row: r, grade: who.student.grade, cls: who.student.cls, student: who.student };
  if (twins && who.twins) twins[r] = who.twins;
  return undefined;
}

function isBlankRow(ws: Worksheet, r: number): boolean {
  let blank = true;
  ws.getRow(r).eachCell((c) => {
    if (cellText(c.value).trim()) blank = false;
  });
  return blank;
}

/** 시트 밖에서 아는 반. sure: 파일·폴더 이름에 적힌 반, 아니면 같은 엑셀의 다른 시트가 모두 이 반 */
export interface IClassHint {
  grade: number;
  cls: number;
  sure: boolean;
}

export function analyzeSheet(ws: Worksheet, roster: IStudent[], chosenCol: number = 0, hint?: IClassHint): ISheetAnalysis {
  let headerRow = findHeader(ws);
  // '2학년 1반'뿐인 제목이 머리글로 잡혔는데 그 아래 표에 '멘토 학번' 칸이 있으면, 그 학번을 낸 학생으로 읽지 않게 진짜 머리글을 본다(R7B-4)
  const top = headerCols(ws, headerRow);
  if (top.length === 1 && findClassOnly(top[0].title) && headerCols(ws, headerRow + 1).some((c) => /학번/.test(c.title) && OTHER_PERSON.test(c.title))) headerRow++;
  const base = analyzeRows(ws, roster, chosenCol, headerRow, false, hint);
  return classBlocks(ws, roster, base, chosenCol ? undefined : hint) || base;
}

function analyzeRows(ws: Worksheet, roster: IStudent[], chosenCol: number, headerRow: number, wide: boolean = false, hint?: IClassHint): ISheetAnalysis {
  const cols = headerCols(ws, headerRow);
  const hits: IRowHit[] = [];
  const unassigned: number[] = [];
  const clash: number[] = [];
  const unknown: number[] = [];
  const samples: number[] = [];
  const twins: { [row: number]: IStudent[] } = {};
  for (let r = headerRow + 1; r <= ws.rowCount; r++) {
    if (isBlankRow(ws, r)) continue;
    if (isSampleRow(ws, r, cols)) {
      samples.push(r);
      continue;
    }
    const h = rowStudent(ws, r, cols, chosenCol, roster, wide, twins);
    if (h && h.clash) clash.push(r);
    if (h && h.unknown) unknown.push(r);
    // 학번과 이름이 다른 학생이면 어느 쪽인지 알 수 없어 반을 정하지 않는다. 선생님이 열을 골랐으면 그 열대로
    if (h && (!h.clash || chosenCol)) hits.push(h);
    else unassigned.push(r);
  }
  const odd = { ...(clash.length ? { clashRows: clash } : {}), ...(unknown.length ? { unknownRows: unknown } : {}) };
  const distinct = new Set(hits.map((h) => (h.student ? `${h.grade}-${h.cls}-${(h.student as IStudentRef).num}` : `${h.row}`)));

  // 학년·반 칸이 따로 있는 표는 한 학생의 기록만 여러 줄이어도 그 칸이 말하는 학생의 것이다(내용에 적힌 다른 반으로 가지 않게, R10A-1).
  // 한 학생뿐이면 시트를 통째로 보낸다: 줄로 나누면 합계·느낀 점·사진이 빠진다(R11A-1)
  const perRow = [/^학년$/, /^반$/].every((re) => cols.some((c) => re.test(tight(c.title))));
  const only = hits[0];
  // 못 읽은 줄이 없으면 한 줄뿐이거나 이름 칸만 있어도 그 학생의 시트(R12A-1)
  // 찾은 학생이 없는 빈 시트에서는 보지 않는다(R14A-1)
  const owner = findStudentByName(ws.name, roster);
  const named = !!findStudentRefs(ws.name).length || !!owner;
  const lone = headerRow > 0 && !!only && !unassigned.length && !named && (perRow || !hint || !hint.sure || sameClass(hint, only));
  // 그 줄에 다른 반 학생이 함께 적혔거나(한 칸에 두 학번, 멘토·멘티, 두 단), 이름만으로 찾았는데 시트 이름·제목이 다른 반이면 정하지 않는다(R13A-1)
  const people = cols.filter((c) => (/학번/.test(c.title) || isNameHead(c.title) || (SUBJECT_PERSON.test(c.title) && /이름|성명/.test(c.title))) && !(hasOwn(cols) && OTHER_PERSON.test(c.title)));
  const withOther = lone && hits.some((h) => people.some((c) => {
    const t = cellText(ws.getRow(h.row).getCell(c.index).value);
    const s = findStudentByName(t, roster);
    return findStudentRefs(t).concat(s ? [s] : []).some((x) => !sameClass(x, only));
  }));
  const saidOther = lone && !perRow && !ownCols(cols, /학번/).length && [ws.name].concat(...sheetLines(ws).filter((l) => l.row < headerRow).map((l) => l.cells.map((c) => c.text))).some((t) => ((c) => !!c && !sameClass(c, only))(findClassOnly(t)));
  // 머리글로 본 줄 위에 다른 학생의 학번이 있으면(개인 보고서의 '학번 | 20108') 아래 줄의 학생(함께한 친구)이 그 시트의 학생이 아니다(R15A-2)
  const above = sheetLines(ws).filter((l) => l.row < headerRow).map((l) => l.cells.map((c) => c.text).join(' | ')).join(' | ');
  const writer = findStudentRefs(above).filter((x) => lookupStudent(roster, x).known);
  const ownerAbove = lone && !perRow && !!only.student && writer.some((x) => !(sameClass(x, only) && x.num === (only.student as IStudentRef).num));
  if (!chosenCol && distinct.size === 1 && only.student && !clash.length && ((perRow && hits.length >= 2) || (lone && !withOther && !saidOther && !ownerAbove) || (!!owner && sameClass(owner, only) && owner.num === (only.student as IStudentRef).num)))
    return { name: ws.name, mode: 'sheet', headerRow, columns: cols, chosenCol, hits: [], unassignedRows: [], ...odd, sheetClass: { grade: only.grade, cls: only.cls, student: only.student } };
  // 시트 이름의 학번이 이 줄들의 학생일 때만 그 학생의 시트로 본다('2-1_12월'은 2학년 1반 12번이 아니다, R15A-3)
  const nameRefs = findStudentRefs(ws.name);
  const titled = nameRefs.length === 1 ? roster.filter((s) => sameClass(s, nameRefs[0]) && s.num === nameRefs[0].num) : [];
  const own = titled.length > 0 && hits.map((h) => h.row).concat(clash).every((r) => cols.some((c) => titled.some((s) => sameStudentName(s, cellText(ws.getRow(r).getCell(c.index).value)))));
  // 한 학생 기록의 한두 줄에 다른 학생 학번이 적혀 있으면 그 줄만 빼고 나눈다(시트를 통째로 그 다른 학생 반에 보내지 않게, R14A-2)
  const mostly = clash.length > 0 && hits.length >= (findClassOnly(ws.name) ? 1 : 2) && clash.length <= hits.length && !own;
  if ((chosenCol && hits.length > 0) || (hits.length >= 2 && (distinct.size >= 2 || perRow)) || mostly) {
    const rows: ISheetAnalysis = { name: ws.name, mode: 'rows', headerRow, columns: cols, chosenCol, hits, unassignedRows: [], ...odd };
    const settled = settleTwins(ws, rows, twins, hint);
    rows.unassignedRows = unassigned.filter((r) => settled.indexOf(r) < 0).concat(samples).sort((a, b) => a - b);
    const twinRows = Object.keys(twins).map(Number).filter((r) => settled.indexOf(r) < 0);
    if (twinRows.length) rows.twinRows = twinRows;
    const sides = chosenCol ? [] : rightSides(ws, headerRow, cols);
    if (sides.length) {
      const one = uniqueClasses(hits).length === 1 && saysClass(ws, headerRow, hits[0], hint) ? hits[0] : undefined;
      const right = hits.filter((h) => addRight(ws, h, sides, roster, one ? roster.filter((s) => sameClass(s, one)) : [])).map((h) => h.row);
      if (right.length) rows.rightRows = right;
    }
    return rows;
  }

  // 머리글이 있는 표에서 한 행만 학번이 읽히고 못 읽은 행이 더 있으면, 여러 반이 섞였을 수 있다.
  // 시트 이름에 반·학생이 적혀 있지 않으면 시트 전체를 한 반으로 보내지 않고 학번 열을 고르게 한다
  if (!chosenCol && headerRow > 0 && (hits.length || clash.length) === 1 && unassigned.length > (hits.length ? 0 : 1) && !findStudentRefs(ws.name).length && !findClassOnly(ws.name)) {
    return { name: ws.name, mode: 'unknown', headerRow, columns: cols, chosenCol, hits, unassignedRows: unassigned };
  }

  // 거의 모든 줄의 학번과 이름이 어긋나면(번호가 하나씩 밀린 명단) 한 학생의 보고서로 보지 않고 열을 고르게 한다(R8A-4)
  if (!chosenCol && headerRow > 0 && clash.length > 1 && !own) {
    return {
      name: ws.name,
      mode: 'unknown',
      headerRow,
      columns: cols,
      chosenCol,
      hits: [],
      unassignedRows: unassigned,
      why: '줄마다 학번과 이름이 서로 다른 학생입니다(학번이 하나씩 밀린 명단일 수 있음). 이름이 맞으면 이름 열을, 학번이 맞으면 학번 열을 골라 주세요.'
    };
  }

  // 시트 전체가 한 학생(또는 한 반)
  const sheetCls = sheetClass(ws, roster, clash);
  if (sheetCls) {
    return { name: ws.name, mode: 'sheet', headerRow, columns: cols, chosenCol, hits: [], unassignedRows: [], ...odd, sheetClass: sheetCls };
  }
  return { name: ws.name, mode: 'unknown', headerRow, columns: cols, chosenCol, hits, unassignedRows: unassigned };
}

// ---------------- 한 시트에 반별 표가 이어진 모양(R5F-1) ----------------

interface IClass {
  grade: number;
  cls: number;
}
/** 빈 칸·병합 뒤 칸을 뺀 한 줄 */
interface ILine {
  row: number;
  cells: { col: number; text: string }[];
}

const NUM_HEAD = /^(학번|번호|번|연번|순번|순|no\.?)$/i;
/** 반이 적히는 칸의 머리글 */
const CLASS_HEAD = /^(학급|반|학년반|학년[·ㆍ/-]반|소속|소속학급)$/;
/** 반 표기만 적힌 칸 */
const CLASS_LABEL = /^(?:[1-3]학년\d{1,2}반|[1-3]-\d{1,2}반|[1-3]\d{2}반)$/;
const keyOf = (c: IClass): string => classKey(c.grade, c.cls);
function sameClass(a: IClass, b: IClass): boolean {
  return a.grade === b.grade && a.cls === b.cls;
}
function uniqueClasses(l: IClass[]): IClass[] {
  return l.filter((c, i) => l.map(keyOf).indexOf(keyOf(c)) === i);
}
const classNames = (l: IClass[]): string => l.map((c) => `${c.grade}학년 ${c.cls}반`).join(', ');
/** 이 자료의 반이 아니라 함께하거나 견준 반을 적는 칸·글('협력 학급', '상대: 2학년 2반') */
const OTHER_CLASS = /^(협력|상대|교류|비교|참관|예선|본선|준결승|결승|\d+강)/;
/** 다른 반과 함께했다는 덧붙임('(2학년 3반과 합동)') */
const JOINT_NOTE = /[(（][^)）]*(합동|함께|교류|협력|연합|대항)[^)）]*[)）]/g;
/** 경기 결과('2학년 3반 승') */
const GAME_RESULT = /\s(승|패|무승부|우승|준우승)$/;
/** 반만 적은 제목('2학년 1반', '2-1반 명단') */
const BARE_TITLE = /^(?:[1-3]학년)?(?:[1-3]-)?\d{1,3}반(명단|명렬표?|\d+명)?$/;
/** 한 모둠·한 편의 보고서 제목 */
const REPORT_TITLE = /\d\s*(모둠|조)(?=$|\s)|보고서$/;
/** 다른 반을 조사한 결과의 제목 */
const SURVEY_TITLE = /설문|조사|응답|의견/;
/** 이름에 한 반이 적혀 있어도 그 반만의 자료는 아님('2학년 1반 외') */
export const AND_MORE = /반\s*(외|등)(?=$|[\s.])/;
const ONE_CLASS_TIP = '한 반 자료면 아래에서 반을 골라 주세요. 여러 반 자료면 ';

function sheetLines(ws: Worksheet): ILine[] {
  const out: ILine[] = [];
  for (let r = 1; r <= ws.rowCount; r++) {
    const cells: ILine['cells'] = [];
    ws.getRow(r).eachCell((c, col) => {
      if (isMergedFollower(c)) return;
      const text = cellText(c.value).trim();
      if (text) cells.push({ col, text });
    });
    if (cells.length) out.push({ row: r, cells });
  }
  return out;
}

/** 표의 머리글 줄(번호·학번·이름 칸이 있는 줄) */
const isTableHead = (l: ILine | undefined): boolean =>
  !!l &&
  l.cells.length >= 2 &&
  l.cells.some((c) => NUM_HEAD.test(tight(c.text)) || isNameHead(c.text)) &&
  !l.cells.some((c) => isStudentCell(tight(withoutExample(c.text))));

/** 제목으로 볼 만한 칸의 반. grade: 앞 제목의 학년('2학년 1반' 다음 '2반'처럼 학년을 줄인 제목) */
function titleClasses(raw: string, grade: number): IClass[] {
  if (OTHER_CLASS.test(raw) || GAME_RESULT.test(raw)) return [];
  const main = raw.replace(JOINT_NOTE, '').trim();
  const text = findClasses(main).length ? main : raw;
  // 문장·안내 글('2학년 3반과 함께 …했다.', '※ …')과 학생을 적은 칸은 제목이 아니다
  if (text.indexOf('반') < 0 || text.length > 60 || /^[※*]/.test(text) || /(다|세요|시오|없음)[\s.!]*$/.test(text)) return [];
  if (findStudentRefs(text.replace(/\d+\s*명/g, '')).length) return [];
  const l = findClasses(text);
  if (l.length === 1 && /반\s*[과와]\s/.test(text)) return [];
  const short = !l.length && grade ? /^(\d{1,2})\s*반(?=$|[\s(:,~·-])/.exec(text) : null;
  return short && +short[1] >= 1 && +short[1] <= MAX_CLASS ? [{ grade, cls: +short[1] }] : l;
}

/** 나란한 두 표: 같은 머리글(학번·이름)이 되풀이되고 한 줄에 다른 반 학생이 함께 있는지. '멘토 | 멘티'처럼 칸 묶음 이름이 따로 있으면 아님 */
function sideBySide(ws: Worksheet, lines: ILine[], a: ISheetAnalysis, roster: IStudent[]): boolean {
  const heads = a.columns.filter((c) => /^학번$/.test(tight(c.title)) || isNameHead(c.title));
  const twice = heads.filter((c) => heads.some((x) => x !== c && tight(x.title) === tight(c.title)));
  if (!twice.length) return false;
  const above = lines.filter((l) => l.row < a.headerRow).pop();
  if (above && above.cells.length > 1 && !above.cells.some((c) => titleClasses(c.text, 1).length)) return false;
  return a.hits.some((h) => {
    const found = twice.map((c) => {
      const t = cellText(ws.getRow(h.row).getCell(c.index).value);
      return findStudentRefs(t)[0] || findStudentByName(t, roster);
    });
    return found.some((s) => !!s && keyOf(s) !== keyOf(h));
  });
}

/** 그 줄 학생의 반을 적는 칸('반', '학반', '소속 학급', '반을 고르세요'). '상대 반'·'희망 학급'은 아님 */
const ROW_CLASS_HEAD = /^(본인|자신|현재|원|소속|원적)?의?(소속)?(학년)?[·ㆍ/-]?(학급|반|학반|소속)([(（?]|[을은의이]|$)/;

/** 그 줄의 반 칸에 적힌 반('2학년 1반', '2-1', '201'. '1반'·'1'은 grade 학년). 반 칸이 없거나 반이 아니면 undefined */
function rowClass(ws: Worksheet, r: number, cols: ICol[], grade: number): IClass | undefined {
  const col = cols.filter((c) => ROW_CLASS_HEAD.test(tight(withoutExample(c.title))))[0];
  const m = col ? /^(?:([1-3])(?:학년|[-./])(\d{1,2})|([1-3])(\d{2})|(\d{1,2}))반?$/.exec(tight(cellText(ws.getRow(r).getCell(col.index).value))) : null;
  return m ? { grade: +(m[1] || m[3] || grade), cls: +(m[2] || m[4] || m[5]) } : undefined;
}

/** 번호 칸이 순번이 아니라 진짜 번호인지(찾은 학생의 번호와 모두 같음) */
function realNumbers(ws: Worksheet, a: ISheetAnalysis): ICol | undefined {
  const col = a.columns.filter((c) => /^번호?$/.test(tight(c.title)))[0];
  return col && a.hits.every((h) => !!h.student && +cellText(ws.getRow(h.row).getCell(col.index).value) === h.student.num) ? col : undefined;
}

/**
 * 이름이 같은 학생이 여럿인 줄(twins)의 학생을 정해 hits에 더한다(R7B-3). 정한 줄 번호를 돌려준다.
 * - 그 줄의 반 칸이 가리키는 반에 그 이름이 하나뿐
 * - 이미 찾은 줄이 모두 한 반이고, 시트·파일 이름이나 제목에도 그 반이 적혀 있고, 그 반에 그 이름이 하나뿐
 * - 이미 찾은 줄이 모두 한 반이고 번호 칸이 모두 진짜 번호이며, 그 반 그 이름 학생의 번호와도 같음
 */
function settleTwins(ws: Worksheet, a: ISheetAnalysis, twins: { [row: number]: IStudent[] }, hint?: IClassHint): number[] {
  const known = uniqueClasses(a.hits);
  const grade = known.every((c) => c.grade === known[0].grade) ? known[0].grade : 0;
  const one = known.length === 1 && !otherBelow(ws, a.headerRow, known[0]) ? known[0] : undefined;
  const sure = !!one && saysClass(ws, a.headerRow, one, hint);
  const num = realNumbers(ws, a);
  const done: number[] = [];
  Object.keys(twins).map(Number).forEach((r) => {
    const c = rowClass(ws, r, a.columns, grade);
    const found = twins[r].filter((s) =>
      c ? sameClass(s, c) : !!one && sameClass(s, one) && (sure || (!!num && +cellText(ws.getRow(r).getCell(num.index).value) === s.num))
    );
    if (found.length !== 1) return;
    a.hits.push({ row: r, grade: found[0].grade, cls: found[0].cls, student: found[0] });
    done.push(r);
  });
  a.hits.sort((x, y) => x.row - y.row);
  return done;
}

/** 시트·파일 이름이나 표 위 제목에 이 반만 적혀 있는지('2학년 1반', '2-1', '201', '1반') */
function saysClass(ws: Worksheet, headerRow: number, c: IClass, hint?: IClassHint): boolean {
  const texts = [ws.name];
  sheetLines(ws).forEach((l) => l.row < headerRow && l.cells.forEach((x) => texts.push(withoutExample(x.text))));
  if (hint && hint.sure) texts.push(`${hint.grade}학년 ${hint.cls}반`);
  if (texts.some((t) => AND_MORE.test(t) || findClasses(t).some((x) => !sameClass(x, c)))) return false;
  return texts.some((t) => findClasses(t).length > 0 || shortClass(t, c));
}

/** '2-1', '201', '1반'처럼 줄여 적은 이 반 */
function shortClass(t: string, c: IClass): boolean {
  // eslint-disable-next-line @rushstack/security/no-unsafe-regexp -- 학년·반 숫자만 끼워 넣음
  const re = new RegExp(`(^|[\\s([<_])(${c.grade}-0?${c.cls}(?![-\\d])|${c.grade}${pad2(c.cls)}(?!\\d)|${c.cls}\\s*반(?!장))`);
  return re.test(t) && (t.match(/\d\s*반/g) || []).length < 2;
}

/** 표 아래쪽에 다른 반 제목이 있는지(반별 표가 이어진 시트) */
function otherBelow(ws: Worksheet, headerRow: number, c: IClass): boolean {
  return sheetLines(ws).some((l) => l.row > headerRow && titleClasses(l.cells[0].text, c.grade).some((x) => !sameClass(x, c)));
}

/** 머리글 위에 적힌 칸 묶음 이름이 서로 다른 역할('멘토 | 멘티')이면 두 단으로 만든 명단이 아니다 */
const ROLE = /^(멘토|멘티|튜터|튜티|짝|상대|친구)\S{0,4}$/;
/** 두 단으로 만든 표('번호 | 성명 | 서명 | 번호 | 성명 | 서명')의 오른쪽 단 칸들 */
function rightSides(ws: Worksheet, headerRow: number, cols: ICol[]): ICol[][] {
  const name = (c: ICol): string => tight(c.title);
  const first = cols.filter((c) => cols.some((x) => x !== c && name(x) === name(c)))[0];
  if (!first) return [];
  let role = false;
  if (headerRow > 1) ws.getRow(headerRow - 1).eachCell((c) => (role = role || ROLE.test(tight(cellText(c.value)))));
  if (role) return [];
  const starts = cols.filter((c) => name(c) === name(first)).map((c) => c.index);
  const sides = starts.map((s, i) => cols.filter((c) => c.index >= s && (i + 1 >= starts.length || c.index < starts[i + 1])));
  return sides.every((l) => l.some((c) => name(c) === '학번' || isNameHead(c.title))) ? sides.slice(1) : [];
}

/** 오른쪽 단의 학생을 hit에 더한다. 왼쪽 학생과 같은 반임이 확실할 때만(mates: 반이 확실하면 그 반 학생). 확인하지 못한 학생이 있으면 true */
function addRight(ws: Worksheet, h: IRowHit, sides: ICol[][], roster: IStudent[], mates: IStudent[]): boolean {
  let left = false;
  const get = (c: number): string => cellText(ws.getRow(h.row).getCell(c).value).trim();
  sides.forEach((cols) => {
    if (!cols.some((c) => (tight(c.title) === '학번' || isNameHead(c.title)) && !!get(c.index))) return;
    const x = rowStudent(ws, h.row, cols, 0, roster, true, undefined, true);
    const s = x ? (!x.clash && !x.unknown && sameClass(x, h) ? x.student : undefined) : byNameCell(cols, get, mates, true).student;
    if (s) h.also = (h.also || []).concat(s);
    else left = true;
  });
  return left;
}

/**
 * 한 시트에 여러 반이 적혀 있는지 보고, 여러 반 명단이 확실하면(적힌 이름이 그 반 명단과 맞음) 반마다 나눈다.
 * 파일·시트 이름이 한 반이면 그 반 자료로 두고, 그 밖에 확실하지 않으면 첫 반 담임께 통째로 보내지 않고 까닭을 적어 unknown으로 둔다.
 * 여러 반이 아니거나, base(줄마다 학생을 찾아 나눈 결과)와 어긋나면 undefined(base를 그대로 씀)
 */
function classBlocks(ws: Worksheet, roster: IStudent[], base: ISheetAnalysis, hint?: IClassHint): ISheetAnalysis | undefined {
  // 시트 이름이 학생이면 그 학생의 보고서
  if (findStudentRefs(ws.name).length === 1 || findStudentByName(ws.name, roster)) return undefined;
  const lines = sheetLines(ws);
  const headLine = lines.filter(isTableHead)[0];
  const stop = (why: string, columns: ISheetAnalysis['columns'], mixed: boolean): ISheetAnalysis => ({
    name: ws.name,
    mode: 'unknown',
    headerRow: headLine ? headLine.row : base.headerRow,
    columns,
    chosenCol: base.chosenCol,
    hits: [],
    unassignedRows: [],
    why,
    ...(mixed ? { mixed } : {})
  });
  const byRows = base.mode === 'rows';
  // 줄마다 학생을 찾지 못했으면 '학생명'·'참가자' 같은 머리글도 이름 칸으로 보고 다시 찾는다
  // 다만 그 줄에 이미 학생이 적혀 있으면('학번 | 20108 | 이름 | ○○○', '조원1 | 20103 ○○○') 머리글이 아니라 개인·모둠 보고서다(R16A-3, R17A-1)
  const nameLine = lines.filter((l) => l.cells.some((c) => isNameHead(c.text)))[0];
  const filled = !!nameLine && nameLine.cells.some((c) => findStudentRefs(c.text).length > 0 || twinsOf(c.text, roster).length > 0);
  const tried = !byRows && !base.chosenCol && nameLine && !filled && !(base.sheetClass && base.sheetClass.student) ? analyzeRows(ws, roster, 0, nameLine.row, true, hint) : undefined;
  const wide = tried && tried.mode === 'rows' && tried.hits.length >= tried.unassignedRows.length ? tried : undefined;
  const table = byRows ? base : wide;
  if (table && !base.chosenCol && sideBySide(ws, lines, table, roster))
    return stop(
      '표가 옆으로 나란히 있고 한 줄에 다른 반 학생이 함께 있어 나누지 않았습니다. 엑셀에서 표를 아래로 이어 붙여 다시 올려 주세요. 한 줄이 한 학생의 기록이면 그 학생의 열을 골라 주세요.',
      table.columns,
      true
    );
  /** 시트나 파일·폴더 이름에 적힌 한 반 */
  const named: IClass | undefined = (AND_MORE.test(ws.name) ? undefined : findClassOnly(ws.name)) || (hint && hint.sure ? hint : undefined);
  const clashName = (c: IClass, found: IClass[]): ISheetAnalysis =>
    stop(
      `${findClassOnly(ws.name) ? '시트 이름' : named ? '파일·폴더 이름' : '제목'}은 ${classNames([c])}인데 다른 반(${classNames(uniqueClasses(found).filter((x) => !sameClass(x, c)))}) 학생 명단도 있어 나누지 않았습니다. ${ONE_CLASS_TIP}엑셀에서 반마다 시트를 따로 나누거나 이름에서 반을 빼고 다시 올려 주세요.`,
      headLine ? headerCols(ws, headLine.row) : [],
      true
    );

  // 1) 반이 적힌 제목 줄과, 반만 적힌 칸(학급 열)을 모은다
  const titles: { [line: number]: IClass[] } = {};
  const labels: { col: number; line: number; c: IClass; own: boolean }[] = [];
  /** 함께하거나 견준 반('협력 학급 | 2학년 2반') */
  const aside: IClass[] = [];
  let grade = 0;
  let side = false;
  let head: ILine | undefined;
  lines.forEach((l, i) => {
    if (isSampleRow(ws, l.row, [])) return;
    const alone = l.cells.length === 1;
    const own = isTableHead(l);
    const overTable = !own && isTableHead(lines[i + 1]);
    if (own) head = l;
    const found = l.cells.map((c, k) => {
      const other = l.cells.length === 2 && k === 1 && OTHER_CLASS.test(tight(l.cells[0].text));
      const t = other ? [] : titleClasses(c.text, alone || overTable ? grade : 0);
      if (other || OTHER_CLASS.test(c.text)) aside.push(...findClasses(c.text));
      return t;
    });
    const all = found.every((x) => x.length > 0);
    let cells = 0;
    const here: IClass[] = [];
    l.cells.forEach((c, k) => {
      if (!found[k].length) return;
      const label = CLASS_LABEL.test(tight(c.text));
      const h = head && !own ? head.cells.filter((x) => x.col === c.col)[0] : undefined;
      const under = h ? tight(h.text) : '';
      // 번호·이름 칸에 반이 적힌 줄은 학생 줄이 아니라 다음 반 제목이다
      const inNum = label && k === 0 && (NUM_HEAD.test(under) || isNameHead(under));
      if (alone || all || inNum || (overTable && (k === 0 || label)) || (own && k === 0 && label) || (k > 0 && CLASS_HEAD.test(tight(l.cells[k - 1].text)))) {
        cells++;
        here.push(...found[k]);
      } else if (label && OTHER_CLASS.test(under)) {
        aside.push(...found[k]); // '상대 반' 칸
      } else if (label) {
        labels.push({ col: c.col, line: i, c: found[k][0], own: CLASS_HEAD.test(under) });
      }
    });
    if (!here.length) return;
    titles[i] = uniqueClasses(here);
    grade = here[here.length - 1].grade;
    if (cells > 1 && titles[i].length > 1) side = true;
  });
  const titleAt = Object.keys(titles).map(Number).sort((a, b) => a - b);
  const inTitles = uniqueClasses(([] as IClass[]).concat(...titleAt.map((i) => titles[i])));
  const marks = labels.filter((x) => x.own || !inTitles.length);
  const inLabels = uniqueClasses(marks.map((x) => x.c));
  const cols = headLine ? headerCols(ws, headLine.row) : [];
  const pick = cols.length ? ' 학번이나 이름이 적힌 열이 있으면 아래에서 골라 주세요.' : '';
  /** 시트 전체를 한 반으로 */
  const whole = (c: IClass): ISheetAnalysis =>
    base.mode === 'sheet' && base.sheetClass && sameClass(base.sheetClass, c)
      ? base
      : { name: ws.name, mode: 'sheet', headerRow: base.headerRow, columns: base.columns, chosenCol: base.chosenCol, hits: [], unassignedRows: [], sheetClass: { grade: c.grade, cls: c.cls } };
  /** 이름만 적힌 칸으로 본 학생 수: c반 학생과 다른 반 학생 */
  const count = (c: IClass): { ours: number; others: number } => {
    const seen: { [name: string]: boolean } = {};
    let ours = 0;
    let others = 0;
    lines.forEach((l) =>
      l.cells.forEach((x) => {
        const name = tight(x.text).replace(/^\d+번?|[(（].*$/g, '');
        if (seen[name]) return;
        seen[name] = true;
        const who = name.length > 1 ? roster.filter((s) => sameStudentName(s, name)) : [];
        if (who.some((s) => sameClass(s, c))) ours++;
        else if (who.length) others++;
      })
    );
    return { ours, others };
  };

  /** 이름 칸으로 찾은 여러 반 명단. 한 반이라고 적힌 자료에 다른 반 학생이 한둘 섞인 것은 아님('2학년 1반 외 …'는 한 반이라고 적힌 것이 아님) */
  const said1 = named || (inTitles.length === 1 && !lines[titleAt[0]].cells.some((c) => AND_MORE.test(c.text)) ? inTitles[0] : undefined);
  const mine = wide ? wide.hits.filter((h) => !!said1 && sameClass(h, said1)).length : 0;
  const list = wide && uniqueClasses(wide.hits).length > 1 && (wide.hits.length - mine) * 4 > mine ? wide : undefined;

  if (inTitles.length < 2 && inLabels.length < 2) {
    if (list) return named ? clashName(named, list.hits) : list;
    // 적힌 학생이 모두 한 반인데 이름·제목의 반과 다르면: 시트 이름·반 칸·번호가 그 학생들 반과 맞을 때만 그 반으로, 아니면 정하지 않는다
    const solo = wide && uniqueClasses(wide.hits).length === 1 ? wide.hits[0] : undefined;
    const told = named || inTitles[0];
    if (wide && solo && told && !sameClass(told, solo)) {
      if (shortClass(ws.name, solo) || !!realNumbers(ws, wide) || wide.hits.every((h) => ((c) => !!c && sameClass(c, h))(rowClass(ws, h.row, wide.columns, h.grade)))) return wide;
      return clashName(told, wide.hits);
    }
    // 반이 어디에도 없으면 '이름' 머리글처럼 찾은 학생의 반으로 나눈다
    if (wide && solo && !told && base.mode === 'unknown') return wide;
    if (base.mode !== 'sheet' || !base.sheetClass || base.sheetClass.student || findClassOnly(ws.name)) return undefined;
    const now = base.sheetClass;
    // 적힌 학생이 모두 한 반이거나 맨 위 제목이 한 반이면, 글 속에 먼저 나온 다른 반('2학년 3반과 함께')이 아니라 그 반
    const all = wide && uniqueClasses(wide.hits).length === 1 && (!inTitles.length || sameClass(wide.hits[0], inTitles[0])) ? wide.hits[0] : undefined;
    const only = all || inTitles[0] || inLabels[0];
    if (only) return !sameClass(only, now) && (all || titleAt[0] === 0 || aside.some((c) => sameClass(c, now))) ? whole(only) : undefined;
    // 글 속에만 적힌 반보다 파일·폴더 이름에 적힌 반이 먼저
    if (hint && hint.sure) return whole(hint);
    // 제목이 아니라 글 속 첫 반으로만 정해졌는데 다른 반도 적혀 있으면 정하지 않는다
    const said = findClasses(lines.filter((l) => l.row <= 40 && !isSampleRow(ws, l.row, [])).map((l) => l.cells.map((c) => c.text).join(' | ')).join(' | '));
    if (said.length < 2) return undefined;
    if (hint && said.some((c) => sameClass(c, hint))) return whole(hint);
    return stop(`여러 반(${classNames(said)})이 적혀 있어 어느 반 자료인지 정하지 못했습니다.${pick}`, cols, false);
  }
  let sure = true;
  let numbers = false;
  if (base.chosenCol) {
    // 열을 고른 경우: 그 열로 나누되, 제목 줄이 아니라 진짜 머리글까지 반별 파일에 넣는다
    if (byRows) return headLine && headLine.row !== base.headerRow ? analyzeRows(ws, roster, base.chosenCol, headLine.row, false, hint) : undefined;
  } else if (!side) {
    const done = splitBlocks(ws, roster, base, lines, titles, inTitles.length > 1 ? [] : marks);
    if (done === 'unsure' || done === 'numbers') {
      sure = false;
      numbers = done === 'numbers';
    } else if (done) return named && !byRows ? clashName(named, done.blocks || []) : done;
  }
  if (list) return named ? clashName(named, list.hits) : list;
  // 줄마다 학생을 찾아 나눈 결과나 적힌 학번으로 정한 반은 그대로 둔다
  if (byRows) return undefined;
  if (base.mode === 'sheet' && base.sheetClass && base.sheetClass.student) return undefined;
  const found = inTitles.length > 1 ? inTitles : inLabels;

  // 2) 여러 반 명단인지 확실하지 않으면, 이름에 적힌 반이나 뚜렷한 한 반의 자료로 둔다(R6A-2)
  const short = found.every((c) => c.grade === found[0].grade) ? titleClasses(ws.name.trim(), found[0].grade) : [];
  const one = named || (short.length === 1 ? short[0] : undefined) || (hint && found.some((c) => sameClass(c, hint)) ? hint : undefined);
  if (one && !numbers) {
    const n = count(one);
    if (n.others < 2 || (!side && n.others <= n.ours)) return whole(one);
  }
  const main = !one && !numbers && mainClass(lines, titles, titleAt, roster, !!headLine);
  if (main && !count(main).others) return whole(main);
  const names = classNames(found);
  if (side) return stop(`여러 반(${names}) 표가 옆으로 나란히 있어 나누지 못했습니다. ${ONE_CLASS_TIP}엑셀에서 반마다 시트를 따로 나눠 다시 올려 주세요.`, [], true);
  if (!sure)
    return stop(
      `여러 반(${names})이 한 시트에 있는데 적힌 이름을 학생 명단에서 확인하지 못해 나누지 않았습니다(번호만으로는 그 반 학생인지 알 수 없습니다). ${ONE_CLASS_TIP}학생 이름 칸을 넣거나 엑셀에서 반마다 시트를 따로 나눠 다시 올려 주세요.${pick}`,
      cols,
      true
    );
  return stop(`여러 반(${names})이 한 시트에 있어 한 반으로 보내지 않았습니다. ${ONE_CLASS_TIP}엑셀에서 반마다 시트를 따로 나눠 다시 올려 주세요.${pick}`, cols, true);
}

/**
 * 여러 반이 적혀 있어도 한 반의 자료임이 뚜렷한 모양의 그 반(R6A-2). 아니면 undefined
 * - 맨 앞에 반·학생 이름을 적은 개인 보고서(번호·이름 표가 없음)
 * - 맨 앞 제목만 활동·보고서('2학년 1반 3모둠 …')이고, 뒤의 다른 반 제목은 모두 그 반 조사 결과
 * - 맨 앞 제목은 한 반이고, 다른 반은 그 반을 함께 적은 견주는 줄('| 2학년 1반 | 2학년 2반')이나 줄 하나짜리 값('2학년 2반 | 78')에만 있음
 */
function mainClass(lines: ILine[], titles: { [line: number]: IClass[] }, titleAt: number[], roster: IStudent[], hasTable: boolean): IClass | undefined {
  const top = lines.filter((l) => l.cells.some((c) => findClasses(c.text).length > 0))[0];
  const topClasses = top ? uniqueClasses(([] as IClass[]).concat(...top.cells.map((c) => findClasses(c.text)))) : [];
  if (!hasTable && topClasses.length === 1 && top.cells.some((c) => roster.some((s) => sameClass(s, topClasses[0]) && sameStudentName(s, c.text)))) return topClasses[0];
  const first = titles[titleAt[0]];
  if (!first || first.length !== 1 || titleAt[0] !== 0) return undefined;
  const text = (i: number): string => lines[i].cells.map((c) => c.text).join(' ');
  const later = titleAt.slice(1).filter((i) => titles[i].some((c) => !sameClass(c, first[0])));
  // 조사 결과: 제목에 설문·조사라고 적었거나, 바로 아래 표가 인원수를 센 표
  const survey = (i: number): boolean =>
    SURVEY_TITLE.test(text(i)) || (/결과|통계/.test(text(i)) && isTableHead(lines[i + 1]) && lines[i + 1].cells.some((c) => /^(인원|비율|명수|학생수)/.test(tight(c.text))));
  if (!survey(0) && later.every(survey)) return first[0];
  if (REPORT_TITLE.test(text(0)) && later.every((i) => /결과|통계/.test(text(i)) && !REPORT_TITLE.test(text(i)))) return first[0];
  const compared = titleAt.slice(1).every((i, k) => {
    const t = titles[i];
    const cells = lines[i].cells;
    if (t.length > 1) return t.some((c) => sameClass(c, first[0])) && cells.length > 1 && !isTableHead(lines[i]) && !isTableHead(lines[i + 1]);
    const next = k + 2 < titleAt.length ? titleAt[k + 2] : lines.length;
    return cells.length > 1 && cells.slice(1).every((c) => /^[\d.,%:]+(점|명|개)?$/.test(tight(c.text))) && next === i + 1;
  });
  return compared ? first[0] : undefined;
}

/**
 * 제목 줄(titles) 또는 학급 열(marks)대로 반별 행을 모은다. 조금이라도 어긋나면 undefined.
 * 모양은 맞아도 반마다 적힌 이름이 그 반 명단과 대부분 맞지 않으면 'unsure'(반별 설문·통계일 수 있음, R6A-1·2).
 * 그중 반 제목(또는 학급 칸)마다 번호가 이어져 이름만 없는 명단처럼 보이면 'numbers'
 */
function splitBlocks(
  ws: Worksheet,
  roster: IStudent[],
  base: ISheetAnalysis,
  lines: ILine[],
  titles: { [line: number]: IClass[] },
  marks: { col: number; line: number; c: IClass }[]
): ISheetAnalysis | 'unsure' | 'numbers' | undefined {
  const byCol = marks.length > 0;
  // 줄마다 반: 제목 줄부터 다음 제목 줄 앞까지, 학급 열이면 그 칸의 반
  const parts: { c: IClass; from: number; to: number }[] = [];
  const loose: number[] = [];
  if (byCol) {
    if (marks.some((m) => m.col !== marks[0].col)) return undefined;
    for (let i = marks[0].line; i < lines.length; i++) {
      const t = cellText(ws.getRow(lines[i].row).getCell(marks[0].col).value);
      const c = CLASS_LABEL.test(tight(t)) ? findClasses(t)[0] : undefined;
      if (c) parts.push({ c, from: i, to: i + 1 });
      else if (!isTableHead(lines[i])) loose.push(lines[i].row);
    }
  } else {
    for (let i = 0; i < lines.length; i++) {
      const t = titles[i];
      if (t && t.length === 1) parts.push({ c: t[0], from: i, to: i + 1 });
      else if (t && parts.length) return undefined;
      else if (parts.length) parts[parts.length - 1].to = i + 1;
    }
  }
  if (!parts.length) return undefined;

  // 첫 반 앞부분(모두의 제목·머리글)에는 학생 줄이 없어야 한다
  const first = parts[0].from;
  let head = lines.slice(0, first).filter(isTableHead).pop();
  for (let i = 0; i < first; i++) {
    if (titles[i] && titles[i].length === 1 && byCol) continue;
    const l = lines[i];
    if ((l.cells.length > 1 && /^\d+$/.test(l.cells[0].text)) || rowStudent(ws, l.row, head ? headerCols(ws, head.row) : [], 0, roster, true)) return undefined;
    if (l.cells.some((c) => !!findStudentByName(c.text, roster))) return undefined;
  }
  // 반 제목이 표 아래에 있는 모양(첫 제목 앞에 줄이 있고 마지막 제목 뒤가 비었음)은 반이 하나씩 밀리므로 나누지 않는다
  if (!byCol && parts[parts.length - 1].to - parts[parts.length - 1].from === 1 && lines.slice(0, first).some((l) => !isTableHead(l))) return undefined;
  // 학급 칸이 빈 줄이 더 많으면 줄마다 반을 적은 표가 아니다
  if (loose.length >= parts.length) return undefined;

  // 반마다 표 모양이 같아야 한다(머리글 줄 수, 한 칸짜리 목록인지)
  const isData = (p: { from: number }, i: number): boolean => (byCol || i !== p.from) && !isTableHead(lines[i]);
  const full = parts.filter((p) => {
    for (let i = p.from; i < p.to; i++) if (isData(p, i)) return true;
    return false;
  });
  if (!full.some((p) => keyOf(p.c) === keyOf(parts[0].c)) || uniqueClasses(full.map((p) => p.c)).length < 2) return undefined;
  const shape = full.map((p) => {
    const own = lines.slice(p.from, p.to);
    return { heads: own.filter(isTableHead).length, wide: own.some((l, k) => isData(p, p.from + k) && l.cells.length > 1) };
  });
  const later = shape.slice(1);
  // 머리글은 반마다 있거나, 첫 반에만 있거나(다른 반 파일에도 넣어 준다)
  const once = shape[0].heads === 1 && later.every((x) => x.heads === 0);
  if (later.some((x) => x.wide !== shape[0].wide) || !(once || later.every((x) => x.heads === shape[0].heads))) return undefined;

  const hits: IRowHit[] = [];
  const clash: number[] = [];
  const unknown: number[] = [];
  let other = 0;
  const nameless: number[] = [];
  const right: number[] = [];
  // ok: 그 반 학생으로 확인한 줄 수, miss: 번호나 이름은 있는데 확인하지 못한 줄 수
  const groups: { c: IClass; rows: number[]; ok: number; miss: number; nums: number }[] = [];
  const top: number[] = [];
  for (let r = 1; r < lines[first].row; r++) top.push(r);
  const firstHead = head || lines.filter(isTableHead)[0];
  full.forEach((p) => {
    let g = groups.filter((x) => keyOf(x.c) === keyOf(p.c))[0];
    if (!g) groups.push((g = { c: p.c, rows: top.slice(), ok: 0, miss: 0, nums: 0 }));
    const mates = roster.filter((s) => s.grade === p.c.grade && s.cls === p.c.cls);
    for (let i = p.from; i < p.to; i++) {
      const l = lines[i];
      // 표 안의 빈 줄도 옮긴다
      if (!byCol) for (let r = i > p.from ? lines[i - 1].row + 1 : l.row; r < l.row; r++) g.rows.push(r);
      if (isTableHead(l)) head = l;
      if (!isData(p, i)) {
        g.rows.push(l.row);
        if (once && p !== full[0] && firstHead) g.rows.push(firstHead.row);
        continue;
      }
      const cols = head ? headerCols(ws, head.row) : [];
      if (isSampleRow(ws, l.row, cols)) {
        loose.push(l.row);
        continue;
      }
      const h = rowStudent(ws, l.row, cols, 0, roster, true);
      const lone = !h && l.cells.length === 1 ? findStudentByName(l.cells[0].text, roster) : undefined;
      const names = cols.filter((c) => isNameHead(c.title));
      const text = (c: { index: number }): string => cellText(ws.getRow(l.row).getCell(c.index).value).trim();
      // 이름 머리글이 없으면 값이 명단 이름과 똑같은 칸을 이름 칸으로 본다('반장'·'이름 없는 열')
      const said = names.length
        ? []
        : l.cells
            .filter((x) => !cols.some((c) => c.index === x.col && OTHER_PERSON.test(c.title)))
            .map((x) => roster.filter((s) => sameStudentName(s, x.text)))
            .filter((x) => x.length > 0);
      const ours = said.map((x) => x.filter((s) => sameClass(s, p.c))[0]).filter((x) => !!x);
      const at = h || lone || (said.length && !ours.length ? said[0][0] : undefined);
      if (h && h.clash) {
        clash.push(l.row);
        loose.push(l.row);
        continue;
      }
      // 제목의 반과 다른 반 학생이 적힌 줄은 어느 반 것인지 알 수 없어 뺀다
      if (at && keyOf(at) !== keyOf(p.c)) {
        other++;
        loose.push(l.row);
        continue;
      }
      if (h && h.unknown) unknown.push(l.row);
      g.rows.push(l.row);
      // 번호는 순번일 때가 많아 번호만으로는 학생을 정하지 않는다(R6A-1)
      const num = cols.filter((c) => /^번호?$/.test(tight(c.title)))[0];
      if (cols.some((c) => NUM_HEAD.test(tight(c.title)) && /^\d+$/.test(text(c)))) g.nums++;
      let student = h ? h.student : lone;
      student = student || byNameCell(cols, (c) => text({ index: c }), mates, true).student;
      if (!student && ours.length === 1) student = ours[0];
      if (student || ours.length) g.ok++;
      else if ((num && /^\d+$/.test(text(num))) || (names.length > 0 && names.some((c) => !!text(c)) && !(num && text(num)))) {
        g.miss++;
        nameless.push(l.row);
      }
      const hit: IRowHit = { row: l.row, ...p.c, ...(student ? { student } : {}) };
      if (head && addRight(ws, hit, rightSides(ws, head.row, cols), roster, mates)) right.push(l.row);
      hits.push(hit);
    }
    // 같은 반 표가 또 이어지면 사이에 빈 줄 하나
    if (!byCol && lines[p.to] && lines[p.to].row > lines[p.to - 1].row + 1) g.rows.push(lines[p.to - 1].row + 1);
  });
  if (other * 2 > hits.length) return undefined;
  const last = (g: { rows: number[] }): void => {
    while (g.rows.length && isBlankRow(ws, g.rows[g.rows.length - 1])) g.rows.pop();
  };
  groups.forEach(last);
  const kept = groups.filter((g) => hits.some((h) => keyOf(h) === keyOf(g.c)));
  if (kept.length < 2) return undefined;
  if (kept.some((g) => !g.ok || g.ok < g.miss)) {
    const bare = byCol || full.every((p) => lines[p.from].cells.some((c) => BARE_TITLE.test(tight(c.text))));
    return bare && kept.reduce((n, g) => n + g.nums, 0) >= kept.length * 2 ? 'numbers' : 'unsure';
  }
  const blocks = kept.map((g) => ({ ...g.c, rows: g.rows }));
  // 줄마다 학생을 찾아 이미 나뉘는 파일은 반이 하나도 달라지지 않을 때만 바꾼다
  if (base.mode === 'rows' && (other || base.hits.some((h) => !blocks.some((b) => keyOf(b) === keyOf(h) && b.rows.indexOf(h.row) >= 0)))) return undefined;
  const headerRow = firstHead ? firstHead.row : 0;
  return {
    name: ws.name,
    mode: 'rows',
    headerRow,
    columns: headerCols(ws, headerRow),
    chosenCol: 0,
    hits,
    unassignedRows: loose.sort((a, b) => a - b),
    ...(clash.length ? { clashRows: clash } : {}),
    ...(unknown.length ? { unknownRows: unknown } : {}),
    ...(nameless.length ? { namelessRows: nameless } : {}),
    ...(right.length ? { rightRows: right } : {}),
    blocks
  };
}

/** 나누기 전에 선생님이 확인할 행 안내(학생 이름 없이 행 번호만) */
export function rowNotes(a: IWorkbookAnalysis): string[] {
  const rows = (l: number[]): string => `${l.slice(0, 8).join(', ')}${l.length > 8 ? ` 등 ${l.length}개` : ''}행`;
  const out: string[] = [];
  a.sheets.forEach((s) => {
    const head = `${a.fileName} › ${s.name}: `;
    if (s.clashRows)
      out.push(
        `${head}${rows(s.clashRows)}은 학번과 이름이 서로 다른 학생입니다. ${
          s.mode === 'rows' && !s.chosenCol
            ? '어느 학생 것인지 알 수 없어 반별 파일에서 뺐습니다. 엑셀에서 고쳐 다시 올리거나, 아래에서 맞는 열(학번이나 이름)을 골라 주세요.'
            : '반과 학생이 맞는지 확인해 주세요.'
        }`
      );
    if (s.unknownRows) out.push(`${head}${rows(s.unknownRows)}의 학번은 학생 명단에 없습니다. 적힌 학번대로 반을 정했으니, 전학생이거나 학번을 잘못 쓴 것인지 확인해 주세요.`);
    if (s.namelessRows) out.push(`${head}${rows(s.namelessRows)}은 적힌 이름을 그 반 명단에서 찾지 못해 학생을 적지 않았습니다(번호는 순번일 수 있음). 반은 제목이나 학급 칸대로 나눴습니다.`);
    if (s.twinRows) out.push(`${head}${rows(s.twinRows)}은 이름이 같은 학생이 학교에 여럿이라 어느 학생인지 정하지 못해 뺐습니다. 엑셀에 학번 칸을 넣어 다시 올려 주세요.`);
    if (s.rightRows) out.push(`${head}${rows(s.rightRows)}은 한 줄에 학생이 둘인데, 오른쪽 학생은 확인하지 못해 참여기록에 적지 않았습니다. 필요하면 한 줄에 한 학생씩 적어 다시 올려 주세요.`);
  });
  return out;
}

function sheetClass(ws: Worksheet, roster: IStudent[], clash: number[]): ISheetAnalysis['sheetClass'] {
  const byNameRef = findStudentRefs(ws.name);
  if (byNameRef.length === 1) return { ...byNameRef[0], student: lookup(roster, byNameRef[0]) };
  const texts: string[] = [];
  const max = Math.min(ws.rowCount, 40);
  for (let r = 1; r <= max; r++) {
    // 학번과 이름이 어긋난 줄의 학번은 내용에 적힌 다른 학생일 수 있어 보지 않는다(R16A-2)
    if (isSampleRow(ws, r, []) || clash.indexOf(r) >= 0) continue;
    ws.getRow(r).eachCell((c) => {
      texts.push(cellText(c.value));
    });
  }
  const all = `${ws.name} | ${texts.join(' | ')}`;
  const refs = findStudentRefs(all);
  const classes = new Set(refs.map((x) => classKey(x.grade, x.cls)));
  if (refs.length && classes.size === 1) return { ...refs[0], student: lookup(roster, refs[0]) };
  const byName = findStudentByName(ws.name, roster);
  if (byName) return { grade: byName.grade, cls: byName.cls, student: byName };
  // 시트 이름의 반이 내용에 적힌 반('2학년 3반과 함께')보다 먼저(R16A-4)
  const co = findClassOnly(ws.name) || findClassOnly(all);
  return co ? { ...co } : undefined;
}

/** named: 파일·폴더 이름에 적힌 한 반(있으면) */
export async function analyzeWorkbook(fileName: string, data: ArrayBuffer, roster: IStudent[], named?: { grade: number; cls: number }): Promise<IWorkbookAnalysis> {
  const wb = await loadWorkbook(fileName, data);
  const list = wb.worksheets.filter((ws) => !isHiddenSheet(ws) && ws.rowCount > 0);
  let sheets = list.map((ws) => analyzeSheet(ws, roster, 0, named && { ...named, sure: true }));
  const found = uniqueClasses(
    ([] as IClass[]).concat(...sheets.map((s): IClass[] => (s.mode === 'rows' ? s.hits : s.mode === 'sheet' && s.sheetClass ? [s.sheetClass] : []))).map((c) => ({ grade: c.grade, cls: c.cls }))
  );
  // 다른 시트가 모두 한 반이면 반별 통계 같은 시트도 그 반 자료
  if (found.length === 1) sheets = sheets.map((s, i) => (s.why ? analyzeSheet(list[i], roster, 0, { ...found[0], sure: false }) : s));
  // 다른 시트로 반별 파일이 만들어지면 이 시트만 따로 반을 고를 수는 없다
  if (found.length) sheets = sheets.map((s) => (s.why ? { ...s, why: s.why.replace(ONE_CLASS_TIP, '이 시트는 반별 파일에서 빠졌습니다. ') } : s));
  return { fileName, sheets, ...(named ? { named } : {}) };
}

// ---------------- 분리해서 새 통합 문서 만들기 ----------------

function copySheetFrame(src: Worksheet, dst: Worksheet): void {
  src.columns.forEach((c, i) => {
    const d = dst.getColumn(i + 1);
    if (c.width) d.width = c.width;
    if (c.hidden) d.hidden = c.hidden;
  });
  if (src.views && src.views.length) dst.views = src.views.map((v) => ({ ...v }));
}

/** 나누는 동안 센 것(계산값이 없어 비게 된 수식 칸 수) */
export interface ISplitStats {
  /** 계산값이 없어 비운 수식 칸(원본 '시트!주소', 겹치지 않게) */
  missing: Set<string>;
  /** 계산값이 있는 수식 칸 수: 하나라도 있으면 엑셀이 계산해 저장한 파일로 본다
   *  (=IF(…,"",…)처럼 결과가 빈 글자인 칸은 계산값 없음처럼 읽혀 오탐이 나므로) */
  withResult: number;
  /** 반별 파일에 옮기지 못한 그림·차트 수 */
  lost?: number;
}

/** 계산값 없는 수식을 알릴지: 수식이 하나도 계산돼 있지 않은 파일(수식만 쓰는 프로그램이 만든 파일)일 때만 */
export function missingResults(stats: ISplitStats): number {
  return stats.withResult === 0 ? stats.missing.size : 0;
}


function copyRow(src: Worksheet, dst: Worksheet, from: number, to: number, stats?: ISplitStats): void {
  const s = src.getRow(from);
  const d = dst.getRow(to);
  if (s.height) d.height = s.height;
  s.eachCell({ includeEmpty: true }, (cell, col) => {
    const t = d.getCell(col);
    const pv = plainValue(cell.value);
    if (stats && isFormula(cell.value) && !isMergedFollower(cell)) {
      if (pv === null || pv === undefined) stats.missing.add(`${src.name}!${cell.address}`);
      else stats.withResult++;
    }
    t.value = pv;
    t.style = { ...cell.style };
  });
}

/**
 * 나눠 담을 칸 값. 수식은 다른 행을 가리킬 수 있어 계산된 값으로 바꾼다.
 * 아래로 채운 수식(공유 수식)은 첫 칸만 'formula'를 갖고 나머지는 'sharedFormula'로 첫 칸을 가리키는데,
 * 그 첫 칸이 다른 반 파일로 가거나 행 위치가 바뀌면 저장할 때 오류가 나므로 이것도 값으로 바꾼다.
 */
export function plainValue(value: ExcelJSType.CellValue): ExcelJSType.CellValue {
  const v = value as unknown as Record<string, unknown> | null;
  if (v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v || ('result' in v && Object.keys(v).length === 1))) {
    // 계산값이 없는 수식(다른 프로그램이 수식만 쓰고 저장한 파일)은 비운다(세어서 알림)
    return (v.result as ExcelJSType.CellValue) ?? null;
  }
  return value;
}

function copyMergesWithin(src: Worksheet, dst: Worksheet, maxRow: number): void {
  const merges: string[] = ((src.model as unknown as { merges?: string[] }).merges || []).slice();
  merges.forEach((rng) => {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(rng);
    if (m && Number(m[4]) <= maxRow) {
      try {
        dst.mergeCells(rng);
      } catch {
        /* 무시 */
      }
    }
  });
}

/** 골라 옮긴 행(rows: 원본 행 번호, 놓인 순서대로) 안에 통째로 들어 있는 병합만 새 자리에 맞춰 옮긴다 */
function copyMergesAt(src: Worksheet, dst: Worksheet, rows: number[]): void {
  const at: { [row: number]: number } = {};
  rows.forEach((r, i) => (at[r] = at[r] || i + 1));
  ((src.model as unknown as { merges?: string[] }).merges || []).forEach((rng) => {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(rng);
    if (!m) return;
    const [top, bottom] = [Number(m[2]), Number(m[4])];
    for (let r = top; r <= bottom; r++) if (!at[r] || at[r] !== at[top] + r - top) return;
    try {
      dst.mergeCells(`${m[1]}${at[top]}:${m[3]}${at[bottom]}`);
    } catch {
      /* 무시 */
    }
  });
}

export function copyWholeSheet(src: Worksheet, dst: Worksheet, stats?: ISplitStats): void {
  copySheetFrame(src, dst);
  for (let r = 1; r <= src.rowCount; r++) copyRow(src, dst, r, r, stats);
  copyMergesWithin(src, dst, Number.MAX_SAFE_INTEGER);
}

/** 시트의 그림을 같은 자리에 옮긴다. 옮기지 못한 수를 돌려준다 */
function copyImages(from: Workbook, src: Worksheet, to: Workbook, dst: Worksheet): number {
  let lost = 0;
  src.getImages().forEach((im) => {
    const pic = from.getImage(Number(im.imageId));
    const at = im.range as unknown as { tl: { model: object }; br?: { model: object }; ext?: object; editAs?: string };
    if (!pic || !pic.buffer || (!at.br && !at.ext)) {
      lost++;
      return;
    }
    const range = { tl: at.tl.model, br: at.br && at.br.model, ext: at.ext, editAs: at.editAs };
    dst.addImage(to.addImage({ buffer: pic.buffer, extension: pic.extension }), range as unknown as ExcelJSType.ImageRange);
  });
  return lost;
}

/** 엑셀 안의 차트 수(ExcelJS는 차트를 읽지 못해 반별 파일에 옮길 수 없음) */
async function countCharts(data: ArrayBuffer): Promise<number> {
  try {
    const zip = await (await loadJSZip()).loadAsync(data);
    return Object.keys(zip.files).filter((n) => /^xl\/charts\/chart\d*\.xml$/.test(n)).length;
  } catch {
    return 0;
  }
}

/** 그 줄에서 적을 학생(두 단 표는 오른쪽 단까지) */
const studentsOf = (h: IRowHit): (IStudent | IStudentRef)[] => (h.student ? [h.student as IStudent | IStudentRef] : []).concat(h.also || []);

function safeSheetName(name: string, used: Set<string>): string {
  let base = name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31) || 'Sheet';
  let n = 2;
  let candidate = base;
  while (used.has(candidate)) {
    const suffix = ` (${n++})`;
    candidate = base.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate);
  base = candidate;
  return base;
}

/**
 * 분석 결과대로 반별 통합 문서를 만든다.
 * 판별 못한 행/시트는 결과에서 빠지고 analysis에 남는다(미리보기에서 경고).
 */
export async function splitWorkbook(
  fileName: string,
  data: ArrayBuffer,
  analysis: IWorkbookAnalysis,
  classCode: (grade: number, cls: number) => string,
  stats?: ISplitStats
): Promise<ISplitOutput[]> {
  const ExcelJS = await loadExcelJS();
  const src = await loadWorkbook(fileName, data);
  let lost = await countCharts(data);
  const byClass = new Map<string, { grade: number; cls: number; wb: Workbook; used: Set<string>; students: (IStudent | IStudentRef)[] }>();
  const bucket = (g: number, c: number): { grade: number; cls: number; wb: Workbook; used: Set<string>; students: (IStudent | IStudentRef)[] } => {
    const k = classKey(g, c);
    let b = byClass.get(k);
    if (!b) {
      b = { grade: g, cls: c, wb: new ExcelJS.Workbook(), used: new Set(), students: [] };
      byClass.set(k, b);
    }
    return b;
  };

  for (const sa of analysis.sheets) {
    const ws = src.getWorksheet(sa.name);
    if (!ws) continue;
    if (sa.mode === 'sheet' && sa.sheetClass) {
      const b = bucket(sa.sheetClass.grade, sa.sheetClass.cls);
      const dst = b.wb.addWorksheet(safeSheetName(sa.name, b.used));
      copyWholeSheet(ws, dst, stats);
      lost += copyImages(src, ws, b.wb, dst);
      if (sa.sheetClass.student) b.students.push(sa.sheetClass.student);
    } else if (sa.mode === 'rows') {
      // 줄로 나눌 때는 어느 학생의 그림인지 확실하지 않아 옮기지 않고 알린다(다른 반에 가지 않게)
      lost += ws.getImages().length;
      if (sa.blocks) {
        sa.blocks.forEach((bl) => {
          const b = bucket(bl.grade, bl.cls);
          const dst = b.wb.addWorksheet(safeSheetName(sa.name, b.used));
          copySheetFrame(ws, dst);
          bl.rows.forEach((r, i) => copyRow(ws, dst, r, i + 1, stats));
          copyMergesAt(ws, dst, bl.rows);
          sa.hits.forEach((h) => h.grade === bl.grade && h.cls === bl.cls && b.students.push(...studentsOf(h)));
        });
        continue;
      }
      const groups = new Map<string, IRowHit[]>();
      sa.hits.forEach((h) => {
        const k = classKey(h.grade, h.cls);
        groups.set(k, [...(groups.get(k) || []), h]);
      });
      groups.forEach((hits) => {
        const b = bucket(hits[0].grade, hits[0].cls);
        const dst = b.wb.addWorksheet(safeSheetName(sa.name, b.used));
        copySheetFrame(ws, dst);
        for (let r = 1; r <= sa.headerRow; r++) copyRow(ws, dst, r, r, stats);
        copyMergesWithin(ws, dst, sa.headerRow);
        let to = sa.headerRow + 1;
        hits.forEach((h) => {
          copyRow(ws, dst, h.row, to++, stats);
          b.students.push(...studentsOf(h));
        });
      });
    }
  }

  if (stats) stats.lost = lost;
  const base = fileName.replace(/\.(xlsx|xlsm|xls)$/i, '');
  const outputs: ISplitOutput[] = [];
  for (const b of Array.from(byClass.values())) {
    const buf = toArrayBuffer((await b.wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
    outputs.push({
      grade: b.grade,
      cls: b.cls,
      fileName: `${base}_${classCode(b.grade, b.cls)}.xlsx`,
      data: buf,
      students: b.students
    });
  }
  return outputs.sort((a, b) => a.grade - b.grade || a.cls - b.cls);
}

/** 참여기록 엑셀(처음 만들 때) */
export const LOG_TABLE = 'ParticipationLog';
/** 참여기록 '파일 링크' 열 위치(0부터) */
export const LOG_LINK_COL = 6;
export const LINK_TEXT = '파일 열기';

/** 엑셀 HYPERLINK 수식은 주소가 255자를 넘으면 오류가 나므로 한글을 풀어 짧게 쓴다 */
export function hyperlinkFormula(url: string): string | undefined {
  if (!/^https?:\/\//.test(url)) return undefined;
  let u = url;
  // 한글 등(UTF-8 여러 바이트)만 풀고 %25·%20 같은 ASCII 표기는 그대로 둔다(U-21: 이름에 %가 든 파일 링크가 깨지지 않게)
  u = url.replace(/(?:%[C-F][0-9A-F](?:%[89AB][0-9A-F]){1,3})+/gi, (m) => {
    try {
      return decodeURIComponent(m);
    } catch {
      return m;
    }
  });
  if (u.length > 255) u = url;
  if (u.length > 255) return undefined;
  return `=HYPERLINK("${u.replace(/"/g, '""')}","${LINK_TEXT}")`;
}

/**
 * Graph(엑셀 표 줄 더하기·칸 쓰기)로 넣을 글자: =·+·-·@(그리고 탭·줄바꿈)로 시작하면 엑셀이 수식으로 받으므로
 * 앞에 '를 붙여 글자로 넣는다(엑셀은 '를 보이지 않고 값에도 넣지 않음). ExcelJS로 처음 만들 때 글자로 들어가는 것과 같게(U-2).
 * 숫자는 그대로.
 */
export function excelTextValue(v: string | number): string | number {
  if (typeof v !== 'string') return v;
  return /^[=+\-@\t\r\n]/.test(v) ? `'${v}` : v;
}

/** 셀에서 링크 주소를 꺼낸다(하이퍼링크, HYPERLINK 수식, 글자 주소 모두) */
export function cellLink(v: ExcelJSType.CellValue): string {
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    const o = v as unknown as Record<string, unknown>;
    if (typeof o.hyperlink === 'string') return o.hyperlink;
    if (typeof o.formula === 'string') {
      const m = /HYPERLINK\(\s*"((?:[^"]|"")+)"/i.exec(o.formula);
      if (m) return m[1].replace(/""/g, '"');
    }
  }
  const t = cellText(v).trim();
  return /^https?:\/\//.test(t) ? t : '';
}

export const LOG_COLUMNS = ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'];

/** 첫 기록과 함께 참여기록 통합 문서를 만든다(빈 표는 엑셀에서 손상으로 보일 수 있어 첫 행들을 같이 넣음) */
export async function createLogWorkbook(title: string, rows: (string | number)[][]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('참여기록');
  ws.addTable({
    name: LOG_TABLE,
    ref: 'A1',
    headerRow: true,
    totalsRow: false,
    style: { theme: 'TableStyleMedium2', showRowStripes: true },
    columns: LOG_COLUMNS.map((n) => ({ name: n, filterButton: true })),
    rows
  });
  // 링크를 진짜 하이퍼링크로(글자로만 넣으면 셀을 한 번 고쳐야 링크가 됨)
  rows.forEach((r, i) => {
    const url = String(r[LOG_LINK_COL] || '');
    if (/^https?:\/\//.test(url)) {
      const cell = ws.getCell(i + 2, LOG_LINK_COL + 1);
      cell.value = { text: LINK_TEXT, hyperlink: url };
      cell.font = { color: { argb: 'FF0563C1' }, underline: true };
    }
  });
  [10, 10, 24, 18, 12, 36, 50, 40, 20, 30, 16].forEach((w, i) => (ws.getColumn(i + 1).width = w));
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  wb.title = title;
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as unknown as ArrayBufferView);
}

/** 두 엑셀 내용이 같은가(바이트가 같거나, 시트 이름·칸 값이 모두 같으면 같음. SharePoint가 문서 속성만 고쳐 바이트가 다를 수 있음) */
export async function sameBookContent(a: ArrayBuffer, b: ArrayBuffer): Promise<boolean> {
  if (a.byteLength === b.byteLength) {
    const x = new Uint8Array(a);
    const y = new Uint8Array(b);
    let eq = true;
    for (let i = 0; i < x.length && eq; i++) if (x[i] !== y[i]) eq = false;
    if (eq) return true;
  }
  try {
    const [wa, wb] = await Promise.all([loadWorkbook('a.xlsx', a), loadWorkbook('b.xlsx', b)]);
    const na = wa.worksheets.map((w) => w.name);
    const nb = wb.worksheets.map((w) => w.name);
    if (JSON.stringify(na) !== JSON.stringify(nb)) return false;
    return wa.worksheets.every((w, i) => JSON.stringify(sheetToRows(w)) === JSON.stringify(sheetToRows(wb.worksheets[i])));
  } catch {
    return false;
  }
}
