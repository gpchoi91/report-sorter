import { createLogWorkbook, loadExcelJS, loadWorkbook, sheetToRows } from '../../src/webparts/reportSorter/services/excelSplit';
import { colName, rangeStart } from '../../src/webparts/reportSorter/services/enrollment';

const ME = { id: 'u-me', displayName: '최기쁨(교육정보부)', mail: 'me@school.kr', userPrincipalName: 'me@school.kr' };
const TEACHERS = ['김하늘', '이바다', '박구름', '정새봄', '한여름', '오가을', '윤겨울', '최기쁨', '서나래', '문다온'];
const STUDENTS = ['홍길동', '김민준', '이서연', '박지호', '최하은', '정도윤', '강서준', '조하린', '윤지우', '장예준'];

/** 가짜 명단 엑셀(담임 명단·계정 시트) */
export async function rosterXlsx(): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const h = wb.addWorksheet('담임 명단');
  h.addRow(['학년', '반', '담임', '담임 이메일']);
  let t = 0;
  for (let g = 1; g <= 3; g++) for (let c = 1; c <= 3; c++) h.addRow([g, c, TEACHERS[t % TEACHERS.length], t === 7 ? ME.mail : `t${t++}@school.kr`]);
  const s = wb.addWorksheet('계정');
  s.addRow(['학년', '반', '번호', '이름', '계정']);
  for (let g = 1; g <= 3; g++)
    for (let c = 1; c <= 3; c++) for (let n = 1; n <= 10; n++) s.addRow([g, c, n, STUDENTS[(n + c) % STUDENTS.length], `26_${g}0${c}${n < 10 ? '0' : ''}${n}@school.kr`]);
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

/** 가짜 참여기록: 활동 셋, 몇 명은 '미제출(활동 참여)' */
async function logXlsx(code: string): Promise<ArrayBuffer> {
  const g = Number(code[0]);
  const c = Number(code.slice(1));
  const rows: (string | number)[][] = [];
  const acts = ['과학 탐구 보고서', '독서 감상문', '진로 체험 소감문'];
  for (let n = 1; n <= 10; n++) {
    const id = `${g}0${c}${n < 10 ? '0' : ''}${n}`;
    const name = STUDENTS[(n + c) % STUDENTS.length];
    acts.forEach((a, i) => {
      if ((n + i) % 4 === 0) return; // 기록 없음
      const miss = (n + i) % 5 === 0;
      rows.push([id, name, a, '2026-12-08 10:00', '김하늘', miss ? '' : `${id}_${a}.hwp`, miss ? '' : 'https://example.com/f', '', '', '', miss ? '미제출(활동 참여)' : '제출']);
    });
  }
  return createLogWorkbook(`${code} 참여기록`, rows);
}

const json = (v: unknown, status = 200): Response =>
  new Response(JSON.stringify(v), { status, headers: { 'Content-Type': 'application/json' } });

const SETTINGS = {
  admins: [{ name: '최기쁨', email: ME.mail }],
  notice: { text: '12월 15일(월)까지 2학기 활동 보고서를 올려 주세요.', tone: 'info' }
};

/** 새 학년도 바꾸기 미리보기: 명단 엑셀을 엑셀 온라인 API처럼 흉내(시트 값만) */
let book: { [sheet: string]: string[][] } | undefined;
async function wbModel(roster: ArrayBuffer): Promise<{ [sheet: string]: string[][] }> {
  if (!book) {
    const wb = await loadWorkbook('r.xlsx', roster);
    book = {};
    wb.worksheets.forEach((w) => (book![w.name] = sheetToRows(w)));
  }
  return book;
}
async function workbook(u: string, method: string, roster: ArrayBuffer, body: unknown): Promise<Response | undefined> {
  const m = /\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(u.split('?')[0]);
  if (!m) return undefined;
  const sheet = decodeURIComponent(m[1]).replace(/''/g, "'");
  const rest = m[2];
  const b = await wbModel(roster);
  const rows = b[sheet];
  if (!rows) return json({ error: { code: 'ItemNotFound', message: 'no sheet' } }, 404);
  if (/^protection/.test(rest)) return json({ protected: false });
  if (/^usedRange/.test(rest)) {
    const w = Math.max(1, ...rows.map((r) => r.length));
    const vals = rows.map((r) => Array.from({ length: w }, (_, i) => r[i] || ''));
    return json({ address: `${sheet}!A1:${colName(w - 1)}${Math.max(1, rows.length)}`, values: vals, formulas: vals });
  }
  const ra = /^range\(address='([A-Z]+\d+):([A-Z]+\d+)'\)(\/clear)?$/.exec(rest);
  if (ra) {
    const a = rangeStart(ra[1]);
    const z = rangeStart(ra[2]);
    for (let r = a.row; r <= z.row; r++)
      for (let c = a.col; c <= z.col; c++) {
        while (rows.length < r) rows.push([]);
        const row = rows[r - 1];
        while (row.length <= c) row.push('');
        if (ra[3]) row[c] = '';
        else if (method === 'PATCH') {
          const v = (body as { values: unknown[][] }).values[r - a.row][c - a.col];
          row[c] = String(v === undefined || v === null ? '' : v).replace(/^'/, '');
        }
      }
    while (rows.length && !rows[rows.length - 1].some((v) => v)) rows.pop();
    return json({});
  }
  return undefined;
}

export async function route(url: string, method: string, roster: ArrayBuffer, q: URLSearchParams, rawBody?: unknown): Promise<Response> {
  const u = decodeURIComponent(url.replace(/^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)/, ''));
  await new Promise((r) => setTimeout(r, 30));
  if (q.get('fail') === 'all') return json({ error: { code: 'accessDenied', message: 'Access denied' } }, 403);
  const body = typeof rawBody === 'string' ? JSON.parse(rawBody) : undefined;
  const wbr = await workbook(u, method, roster, body);
  if (wbr) return wbr;
  if (method !== 'GET') return json({ id: 'x', name: q.get('fail') === 'write' ? '' : '보관본.xlsx', webUrl: 'https://example.com' });
  if (u.indexOf('/me?') === 0 || u === '/me') return json(ME);
  if (/^\/sites\/[^/]+:/.test(u)) return json({ id: 'site1' });
  if (/^\/sites\/site1\/drive/.test(u)) return json({ id: 'd1' });
  if (u.indexOf('/shares/') === 0) return json({ id: 'f-parent', webUrl: 'https://example.com/f', parentReference: { driveId: 'd1' } });
  if (u.indexOf('편의 기능 설정.json:/content') >= 0) return json(SETTINGS);
  if (u.indexOf('/items/f-parent:/') === 0 && u.indexOf('/content') < 0)
    return json({ id: 'f-settings', name: '00. 앱 설정', webUrl: 'https://example.com/s', folder: { childCount: 1 } });
  // 새 학년도 바꾸기: 명단·시간표 파일 항목
  if (/\/root:\/.*대진고 학생 계정[^:]*\.xlsx$/.test(u.split('?')[0])) return json({ id: 'roster-item', name: '명단.xlsx', webUrl: 'https://example.com/roster' });
  if (/\/root:\/.*시간표\(담임, 반별\)\.xlsx$/.test(u.split('?')[0])) return json({ id: 'sched-item', name: '시간표(담임, 반별).xlsx', webUrl: 'https://example.com/sched' });
  const itm = /\/items\/(roster-item|sched-item)(\?|$)/.exec(u);
  if (itm)
    return json({ id: itm[1], name: itm[1] === 'roster-item' ? '명단.xlsx' : '시간표(담임, 반별).xlsx', webUrl: 'https://example.com/f', eTag: '"1"', parentReference: { id: 'p1', driveId: 'd1' } });
  if (/\/items\/roster-item\/content/.test(u)) return new Response(roster, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  if (/명단|계정|roster/.test(u) && /:\/content/.test(u)) return new Response(roster, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  const logM = /(\d{3}) 참여기록\.xlsx/.exec(u);
  if (logM) return json({ id: `log-${logM[1]}`, name: `${logM[1]} 참여기록.xlsx`, webUrl: 'https://example.com/log' });
  const logC = /\/items\/log-(\d{3})\/content/.exec(u);
  if (logC) return new Response(await logXlsx(logC[1]), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  if (/\/content/.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  if (/\/root:\//.test(u) || /\/items\/[^/]+:\//.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  return json({ value: [] });
}
