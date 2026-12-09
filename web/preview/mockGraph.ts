import { createLogWorkbook, loadExcelJS } from '../../src/webparts/reportSorter/services/excelSplit';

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

export async function route(url: string, method: string, roster: ArrayBuffer, q: URLSearchParams): Promise<Response> {
  const u = decodeURIComponent(url.replace(/^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)/, ''));
  await new Promise((r) => setTimeout(r, 30));
  if (q.get('fail') === 'all') return json({ error: { code: 'accessDenied', message: 'Access denied' } }, 403);
  if (method !== 'GET') return json({ id: 'x', name: 'x', webUrl: 'https://example.com' });
  if (u.indexOf('/me?') === 0 || u === '/me') return json(ME);
  if (/^\/sites\/[^/]+:/.test(u)) return json({ id: 'site1' });
  if (/^\/sites\/site1\/drive/.test(u)) return json({ id: 'd1' });
  if (u.indexOf('/shares/') === 0) return json({ id: 'f-parent', webUrl: 'https://example.com/f', parentReference: { driveId: 'd1' } });
  if (u.indexOf('편의 기능 설정.json:/content') >= 0) return json(SETTINGS);
  if (u.indexOf('/items/f-parent:/') === 0 && u.indexOf('/content') < 0)
    return json({ id: 'f-settings', name: '00. 앱 설정', webUrl: 'https://example.com/s', folder: { childCount: 1 } });
  if (/명단|계정|roster/.test(u) && /:\/content/.test(u)) return new Response(roster, { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  const logM = /(\d{3}) 참여기록\.xlsx/.exec(u);
  if (logM) return json({ id: `log-${logM[1]}`, name: `${logM[1]} 참여기록.xlsx`, webUrl: 'https://example.com/log' });
  const logC = /\/items\/log-(\d{3})\/content/.exec(u);
  if (logC) return new Response(await logXlsx(logC[1]), { status: 200, headers: { 'Content-Type': 'application/octet-stream' } });
  if (/\/content/.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  if (/\/root:\//.test(u) || /\/items\/[^/]+:\//.test(u)) return json({ error: { code: 'itemNotFound', message: 'not found' } }, 404);
  return json({ value: [] });
}
