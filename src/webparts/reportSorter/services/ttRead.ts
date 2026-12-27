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
      .map((x) => ({ c: x.c, text: String(x.text || '').normalize('NFC').replace(/[\s|]+/g, ' ').trim() }))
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
    if (ext === 'hwp' || ext === 'hwpx') r = await readCertFile(file, () => onStatus('한글 파일을 읽는 중...'), true);
    else {
      const tool: ICertReaders = await loadCertReaders();
      if (!tool.readPlain) throw new CertReadError('이 화면에서는 이 파일을 읽을 수 없습니다. 엑셀로 올려 주세요.');
      r = await tool.readPlain(file, ext === 'pdf', onStatus);
    }
    const ocr = r.ocr;
    // 머리글이 첫 쪽에만 있는 표가 많아, 칸 수가 같은 쪽은 한 자료로 잇는다
    const wide = (l: ICertRow[]): number => Math.max(0, ...l.map((x) => (x.length > 1 ? x[x.length - 1].c : 0)));
    const joined: { from: number; to: number; rows: ICertRow[] }[] = [];
    r.pages.forEach((p, i) => {
      const last = joined[joined.length - 1];
      if (last && (!wide(p.rows) || !wide(last.rows) || wide(p.rows) === wide(last.rows))) {
        last.rows = last.rows.concat(p.rows);
        last.to = i + 1;
      } else joined.push({ from: i + 1, to: i + 1, rows: p.rows });
    });
    out = joined.map((p) => ({ file: file.name, part: joined.length > 1 ? `${p.from}${p.to > p.from ? `~${p.to}` : ''}쪽` : '', rows: toRows(p.rows), ...(ocr ? { ocr } : {}) }));
  }
  out = out.filter((s) => s.rows.length > 0);
  if (!out.length) throw new CertReadError(ext === 'xlsx' ? '엑셀에 글자가 없습니다.' : '글자를 찾지 못했습니다. 엑셀이나 더 또렷한 파일로 올려 주세요.');
  return out;
}

// ---------------------------------------------------------------- 학생 정보 가리기

const ID = /(?<!\d|\d[.,])[1-3](?:0[1-9]|1\d|20)(?:0[1-9]|[1-4]\d)(?!\d|[.,]\d)/g;
const PARTICLE = '(?:이?(?:는|가|를|도|의|랑)|은|이|을|와|과|만|에|에게|에게서|한테|께|께서|으로|로|하고|부터|까지|처럼|보다|아|야|네|때문에|빼고)';
/** 이름 바로 뒤에 와도 이름인 말(학생, 군, 님, 토씨). 다른 글자가 이어지면 다른 말로 본다 */
const after = `(?=$|[^가-힣]|\\s*학생|(?:군|양|님|네|씨|부|모)?(?:이?${PARTICLE})?(?:는|도|만|은)?(?![가-힣]))`;
/** 이름 앞에 붙어도 되는 말: 3반홍길동, 1학년홍길동, 학생홍길동, 반장홍길동 */
const before = '(?:(?<![가-힣])|(?<=학생|학년|\\d\\s*반|\\d\\s*번|반장|회장))';
const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** 시수표에 흔한 말과 같은 이름: '학생'이 붙거나 학번과 한 줄에 있을 때만 이름으로 본다(3시간 이상, 하루에 4시간) */
const COMMON = '이상 이하 이내 이수 이동 이번 이론 이후 이전 하루 하나 정원 정보 정규 전원 전체 전공 한주 한반 한국 주당 주간 기하 미적 미정 공강 공동 강의 강사 고정 고전 안내 배정 배치 성명 교사 교과 과목 담임 담당 시간 시수 교시 오전 오후 음악 미술 체육 도덕 국어 영어 수학 과학 사회 역사 지리 윤리 경제 정치 물리 화학 생명 지구 기술 가정 한문 진로 문학 독서 작문 화법 언어 매체 확률 통계 심화 선택 묶음 합반 특별 지원 연구 부장 여유 채움 비고 기타 소계 합계 총계 조정 변경 신규 유지 남음 모두'.split(' ');
/** 이름을 찾는 모양: 글자 사이를 띄워 쓴 것(홍 길 동, 홍 길동)까지. 두 글자 이름을 띄운 것은 앞뒤에 다른 말이 없을 때만 */
const nameRe = (n: string, flag: string = ''): RegExp => {
  const l = Array.from(n.replace(/\s/g, '')).map(esc);
  if (COMMON.indexOf(n) >= 0) return new RegExp(`(?<=학생\\s*)${l.join('')}|(?<![가-힣])${l.join('')}(?=\\s*학생)`, flag);
  // 세 글자부터는 앞뒤에 무엇이 붙어도 가린다. '이동수업', '정기고사' 같은 말만 빼고(잘못 가린 것은 화면에서 풀 수 있다)
  return new RegExp(l.length > 2 ? `${l.join('\\s*')}(?!(?<=수)업|(?<=고)사)` : `${before}${l.join('')}${after}|(?<![가-힣]|[가-힣] )${l.join('\\s+')}${after}`, flag);
};
/** 학번이 있는 줄에 홀로 적힌 이름(흔한 말과 같아도 이름이 맞다) */
const withId = (line: string): boolean => new RegExp(ID.source).test(line) || /[1-3]-\d{1,2}-\d{1,2}/.test(line);
const lone = (n: string): RegExp => new RegExp(`(?:^|\\|)\\s*${esc(n)}\\s*(?=\\||$)`);
/** 선생님 이름은 가리는 동안 다른 글자로 바꿔 둔다(학생 이름과 겹쳐 '김지'+'은'처럼 잘못 가리지 않게) */
const guard = (text: string, teachers: string[]): { text: string; back: (t: string) => string } => {
  const l = teachers.map((t) => t.replace(/\(.*\)$/, '').trim()).filter((t, i, a) => t.length > 1 && a.indexOf(t) === i && text.indexOf(t) >= 0).sort((a, b) => b.length - a.length);
  let out = text;
  l.forEach((t, i) => (out = out.split(t).join(`\ue000${String.fromCharCode(0xe100 + i)}\ue001`)));
  return { text: out, back: (t) => t.replace(/\ue000([\ue100-\uf8ff])\ue001/g, (_, c: string) => l[c.charCodeAt(0) - 0xe100]) };
};

/** 자료에 든 학생 이름(선생님 이름과 같으면 뺌). 화면에 '가림'으로 보인다 */
export function studentNamesIn(text: string, students: Pick<IStudent, 'name'>[], teachers: string[]): string[] {
  const keep: { [n: string]: boolean } = {};
  teachers.forEach((t) => (keep[t.replace(/\(.*\)$/, '').replace(/\s/g, '')] = true));
  const seen: { [n: string]: boolean } = {};
  const out: string[] = [];
  const safe = guard(text, teachers).text;
  const squashed = safe.replace(/\s/g, '');
  const listed = safe.split('\n').filter(withId);
  const inner = teachers.map((t) => t.replace(/\(.*\)$/, '').trim()).filter((t) => t.length > 1);
  students.forEach((s) => {
    const n = String(s.name || '').replace(/\s/g, '');
    // 선생님 이름이 들어 있는 더 긴 이름(이솔 선생님, 이솔비 학생)은 바꿔 두지 않은 글에서 찾는다
    const long = inner.some((t) => n.length > t.length && n.indexOf(t) >= 0);
    if (seen[n] || n.length < 2 || keep[n] || (!long && squashed.indexOf(n) < 0)) return;
    seen[n] = true;
    if ((nameRe(n).test(long ? text : safe) || listed.some((l) => lone(n).test(l))) && !new RegExp(`(?<![가-힣])${esc(n)}\\s*(선생님|교사|쌤)`).test(safe)) out.push(n);
  });
  return out;
}
/** 주민등록번호, 전화번호, 메일 주소(시간표에 쓰지 않는 개인정보) */
const PRIVATE = /\d{6}\s*-\s*[1-8]\d{6}|(?<!\d)01[016-9][-. ]?\d{3,4}[-. ]?\d{4}(?!\d)|(?<!\d)0\d{1,2}[-. ]\d{3,4}[-. ]\d{4}(?!\d)|[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g;
/** 학생 이름과 학번, 그 밖의 개인정보를 가린다. teachers = 가리면 안 되는 선생님 이름 */
export function maskText(text: string, names: string[], teachers: string[] = []): string {
  const inner = teachers.map((t) => t.replace(/\(.*\)$/, '').trim()).filter((t) => t.length > 1);
  const first = names.filter((n) => inner.some((t) => n.length > t.length && n.indexOf(t) >= 0) && teachers.indexOf(n) < 0);
  const g = guard(first.reduce((t, n) => t.replace(nameRe(n, 'g'), '○○○'), text), teachers);
  let t = g.text
    .replace(PRIVATE, '(가림)')
    .replace(ID, '#####')
    // '1학년 3반 2번 이어서'는 학번이 아니다
    .replace(/([1-3])\s*학년\s*(\d{1,2})\s*반\s*(\d{1,2})\s*번(?!째|\s*(?:이어|붙|연달|연강|씩|만))/g, '#학년 #반 #번')
    .replace(/(?<![\d-])[1-3]-\d{1,2}-\d{1,2}(?![\d-])/g, '#-#-#');
  names.forEach((n) => (t = t.replace(nameRe(n, 'g'), '○○○')));
  return g.back(t);
}
/** 이름을 찾을 글: 파일 이름과 시트 이름까지(코파일럿에 함께 보내므로) */
export const sheetText = (s: ITtSheet[]): string => s.map((x) => `${x.file}\n${x.part}\n` + x.rows.map((r) => r.cells.map((c) => c.text).join(' | ')).join('\n')).join('\n');
export const maskSheets = (l: ITtSheet[], names: string[], teachers: string[] = []): ITtSheet[] =>
  l.map((s) => ({
    ...s,
    file: maskText(s.file, names, teachers),
    part: maskText(s.part, names, teachers),
    rows: s.rows.map((r) => {
      const list = withId(r.cells.map((c) => c.text).join(' | '));
      return { n: r.n, cells: r.cells.map((c) => ({ c: c.c, text: list && names.indexOf(c.text.replace(/\s/g, '')) >= 0 ? '○○○' : maskText(c.text, names, teachers) })) };
    })
  }));
