import { CertReadError, ICertReaders, ICertRow, loadCertReaders, readCertFile } from './volunteerCert';
import { loadWorkbook, sheetToRows } from './excelSplit';
import type { IStudent } from './classify';

/**
 * 시간표 짜기에 올린 자료(엑셀, 한글, PDF, 사진)를 글자 표로 읽는다. 모두 선생님 브라우저 안에서 읽고,
 * 코파일럿에는 파일이 아니라 여기서 읽은 글만 보낸다. 학생 이름과 학번은 보내기 전에 가린다.
 */
export interface ITtRow {
  /** 화면에 보일 줄 번호 */
  n: number;
  cells: ICertRow;
}
export interface ITtSheet {
  /** 파일 이름 */
  file: string;
  /** 시트 이름이나 쪽(하나뿐이면 빈 글) */
  part: string;
  rows: ITtRow[];
  /** 그림에서 읽은 글자(틀릴 수 있음) */
  ocr?: boolean;
}

export const TT_ACCEPT = '.xlsx,.csv,.txt,.hwpx,.hwp,.pdf,.png,.jpg,.jpeg';
const extOf = (n: string): string => (/\.([a-z0-9]+)$/i.exec(n) || ['', ''])[1].toLowerCase();
/** 자료 이름을 짧게: '2027 교과별 시수표.xlsx' → '2027 교과별 시수표' */
export const shortFile = (n: string): string => n.replace(/\.[a-z0-9]+$/i, '').slice(0, 24);
export const sheetName = (s: ITtSheet): string => `${shortFile(s.file)}${s.part ? ` ${s.part}` : ''}`;

function toRows(rows: ICertRow[]): ITtRow[] {
  const out: ITtRow[] = [];
  let table = false;
  rows.forEach((r, i) => {
    let cells = r
      .map((x) => ({ c: x.c, text: String(x.text || '').normalize('NFC').replace(/\s+/g, ' ').trim() }))
      .filter((x) => !!x.text)
      // 엑셀이 '1-4'(1~4반, 1학년 4반)를 날짜로 바꿔 놓은 칸
      .map((x) => ({ c: x.c, text: x.text.replace(/^\d{4}-(\d\d)-(\d\d)$/, (_, m: string, d: string) => `${Number(m)}-${Number(d)}`) }));
    // 가로로 합친 제목 줄은 같은 글이 칸마다 되풀이된다. 표 안에서는 같은 이름이나 시간이 이어질 수 있어 긴 글만 합친다
    const same = cells.length > 1 && cells.every((x) => x.text === cells[0].text);
    if (same && (cells[0].text.length > 8 || (!table && !/^\d+$/.test(cells[0].text)))) cells = [cells[0]];
    else if (cells.length > 1) table = true;
    if (cells.length) out.push({ n: i + 1, cells });
  });
  return out;
}
/** csv: 따옴표 안의 쉼표와 줄바꿈까지 */
function csvRows(t: string, by: string): ICertRow[] {
  const rows: string[][] = [[]];
  let cur = '';
  let quoted = false;
  for (let i = 0; i < t.length; i++) {
    const c = t.charAt(i);
    if (quoted) {
      if (c === '"' && t.charAt(i + 1) === '"') (cur += '"', i++);
      else if (c === '"') quoted = false;
      else cur += c;
    } else if (c === '"' && !cur.trim()) (quoted = true), (cur = '');
    else if (c === by) (rows[rows.length - 1].push(cur), (cur = ''));
    else if (c === '\n') (rows[rows.length - 1].push(cur), rows.push([]), (cur = ''));
    else if (c !== '\r') cur += c;
  }
  rows[rows.length - 1].push(cur);
  return rows.map((r) => r.map((text, c) => ({ c, text })));
}

/** 파일 하나를 읽는다. 못 읽으면 CertReadError(선생님께 보일 글) */
export async function readTtFile(file: File, onStatus: (s: string) => void = () => undefined): Promise<ITtSheet[]> {
  const ext = extOf(file.name);
  if (ext === 'xls') throw new CertReadError('예전 엑셀(.xls)은 읽을 수 없습니다. 엑셀에서 .xlsx로 저장해 올려 주세요.');
  if (TT_ACCEPT.split(',').indexOf(`.${ext}`) < 0) throw new CertReadError('엑셀, 한글, PDF, 사진(jpg, png)만 올릴 수 있습니다.');
  if (file.size > 40 * 1024 * 1024) throw new CertReadError('파일이 너무 큽니다(40MB까지).');
  onStatus('읽는 중...');
  let out: ITtSheet[] = [];
  if (ext === 'xlsx') {
    let wb;
    try {
      wb = await loadWorkbook(file.name, await file.arrayBuffer());
    } catch {
      throw new CertReadError('엑셀을 열지 못했습니다. 암호가 걸려 있으면 풀어서 다시 저장해 올려 주세요.');
    }
    const ws = wb.worksheets.filter((s) => s.state === 'visible' || !s.state);
    out = ws.map((s) => ({ file: file.name, part: ws.length > 1 || !/^(sheet|시트)\s*\d*$/i.test(s.name) ? s.name : '', rows: toRows(sheetToRows(s).map((r) => r.map((text, c) => ({ c, text })))) }));
  } else if (ext === 'csv' || ext === 'txt') {
    const buf = await file.arrayBuffer();
    let text = new TextDecoder('utf-8').decode(buf);
    if (text.indexOf('\ufffd') >= 0) text = new TextDecoder('euc-kr').decode(buf);
    out = [{ file: file.name, part: '', rows: toRows(csvRows(text.replace(/^\ufeff/, ''), ext === 'csv' ? ',' : '\t')) }];
  } else {
    let r;
    if (ext === 'hwp' || ext === 'hwpx') r = await readCertFile(file, () => onStatus('한글 파일을 읽는 중...'));
    else {
      const tool: ICertReaders = await loadCertReaders();
      if (!tool.readPlain) throw new CertReadError('이 화면에서는 이 파일을 읽을 수 없습니다. 엑셀로 올려 주세요.');
      r = await tool.readPlain(file, ext === 'pdf', onStatus);
    }
    const ocr = r.ocr;
    out = r.pages.map((p, i) => ({ file: file.name, part: r.pages.length > 1 ? `${i + 1}쪽` : '', rows: toRows(p.rows), ...(ocr ? { ocr } : {}) }));
  }
  out = out.filter((s) => s.rows.length > 0);
  if (!out.length) throw new CertReadError(ext === 'xlsx' ? '엑셀에 글자가 없습니다.' : '글자를 찾지 못했습니다. 엑셀이나 더 또렷한 파일로 올려 주세요.');
  return out;
}

// ---------------------------------------------------------------- 학생 정보 가리기

const ID = /(?<!\d|\d[.,])[1-3](?:0[1-9]|1\d|20)(?:0[1-9]|[1-4]\d)(?!\d|[.,]\d)/g;
const after = '(?=$|[^가-힣]|학생|(?:군|양|님|은|는|이|가|을|를|의|와|과|도|만|에|에게|께|한테|이랑|랑|하고|부터|까지)(?![가-힣]))';
const before = '(?<![가-힣]|[가-힣] )';
const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** 이름을 찾는 모양: 글자 사이를 띄워 쓴 것(홍 길 동)과 앞에 '학생'이 붙은 것까지. 띄운 두 글자 이름은 앞뒤에 다른 말이 없을 때만 */
const nameRe = (n: string, flag: string = ''): RegExp => {
  const l = Array.from(n.replace(/\s/g, '')).map(esc);
  return new RegExp(`(?:(?<![가-힣])|(?<=학생))${l.join('')}${after}|${before}${l.join('\\s+')}${after}`, flag);
};

/** 자료에 든 학생 이름(선생님 이름과 같으면 뺌). 화면에 '가림'으로 보인다 */
export function studentNamesIn(text: string, students: Pick<IStudent, 'name'>[], teachers: string[]): string[] {
  const keep: { [n: string]: boolean } = {};
  teachers.forEach((t) => (keep[t.replace(/\(.*\)$/, '').replace(/\s/g, '')] = true));
  const seen: { [n: string]: boolean } = {};
  const out: string[] = [];
  const squashed = text.replace(/\s/g, '');
  students.forEach((s) => {
    const n = String(s.name || '').replace(/\s/g, '');
    if (seen[n] || n.length < 2 || keep[n] || squashed.indexOf(n) < 0) return;
    seen[n] = true;
    if (nameRe(n).test(text) && !new RegExp(`(?<![가-힣])${esc(n)}\\s*(선생님|교사|쌤)`).test(text)) out.push(n);
  });
  return out;
}
/** 주민등록번호, 전화번호, 메일 주소(시간표에 쓰지 않는 개인정보) */
const PRIVATE = /\d{6}\s*-\s*[1-8]\d{6}|(?<!\d)01[016-9][-. ]?\d{3,4}[-. ]?\d{4}(?!\d)|(?<!\d)0\d{1,2}[-. ]\d{3,4}[-. ]\d{4}(?!\d)|[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g;
/** 학생 이름과 학번, 그 밖의 개인정보를 가린다 */
export function maskText(text: string, names: string[]): string {
  let t = text.replace(PRIVATE, '(가림)').replace(ID, '#####').replace(/([1-3])\s*학년\s*(\d{1,2})\s*반\s*(\d{1,2})\s*번(?!째)/g, '#학년 #반 #번').replace(/(?<![\d-])[1-3]-\d{1,2}-\d{1,2}(?![\d-])/g, '#-#-#');
  names.forEach((n) => (t = t.replace(nameRe(n, 'g'), '○○○')));
  return t;
}
/** 이름을 찾을 글: 파일 이름과 시트 이름까지(코파일럿에 함께 보내므로) */
export const sheetText = (s: ITtSheet[]): string => s.map((x) => `${x.file}\n${x.part}\n` + x.rows.map((r) => r.cells.map((c) => c.text).join(' | ')).join('\n')).join('\n');
export const maskSheets = (l: ITtSheet[], names: string[]): ITtSheet[] =>
  l.map((s) => ({ ...s, file: maskText(s.file, names), part: maskText(s.part, names), rows: s.rows.map((r) => ({ n: r.n, cells: r.cells.map((c) => ({ c: c.c, text: maskText(c.text, names) })) })) }));
