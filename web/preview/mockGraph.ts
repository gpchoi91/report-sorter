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
  training: {
    depts: { d1: { id: 'd1', name: '연구부' }, d2: { id: 'd2', name: '교육정보부' }, d3: { id: 'd3', name: '교무부' } },
    managers: { d1: [{ name: '최기쁨', email: ME.mail }], d2: [{ name: '김하늘', email: 't0@school.kr' }] }
  },
  notice: { text: '12월 15일(월)까지 2학기 활동 보고서를 올려 주세요.', tone: 'info' }
};

/** 연수증 제출 미리보기: 연수 셋, 몇 분은 냄 */
const USERS = TEACHERS.map((n, i) => ({
  id: i === 7 ? ME.id : `u${i}`,
  displayName: `${n}(${['교무부', '연구부', '교육정보부'][i % 3]})`,
  mail: i === 7 ? ME.mail : `t${i}@school.kr`,
  userPrincipalName: i === 7 ? ME.mail : `t${i}@school.kr`,
  department: ['교무부', '연구부', '교육정보부'][i % 3],
  accountEnabled: true
}));
const day = (n: number): string => {
  const d = new Date();
  d.setDate(d.getDate() + n);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};
const TRAININGS = [
  { id: 'tr-1', deptId: 'd1', deptName: '연구부', no: 1, title: '교원 성인지 감수성 연수', required: true, start: day(-10), end: day(3), target: 'all', desc: '중앙교육연수원에서 1시간 온라인 연수를 듣고 이수증을 올려 주세요.', link: 'https://example.com', remindDates: [day(2)] },
  { id: 'tr-2', deptId: 'd1', deptName: '연구부', no: 2, title: '수업나눔 연수', required: false, end: day(20), target: 'all' },
  { id: 'tr-3', deptId: 'd2', deptName: '교육정보부', no: 1, title: '개인정보보호 연수', required: true, end: day(-1), target: 'all' }
].map((t) => ({ year: new Date().getMonth() + 1 >= 3 ? new Date().getFullYear() : new Date().getFullYear() - 1, by: '최기쁨', byEmail: ME.mail, at: '2026-12-01T00:00:00Z', folderId: 'cert', folderUrl: 'https://example.com', ...t }));
const SUBS: { [id: string]: string[] } = { 'tr-1': ['t0@school.kr', 't1@school.kr', 't2@school.kr'], 'tr-2': [ME.mail], 'tr-3': ['t3@school.kr'] };
const fileItem = (id: string, name: string, at = '2026-12-08T01:00:00Z'): unknown => ({ id, name, webUrl: 'https://example.com', lastModifiedDateTime: at, file: { mimeType: 'x' } });

function trainingRoute(u: string): Response | undefined {
  if (u.indexOf('/groups?') === 0) return json({ value: [{ id: 'g1' }] });
  if (u.indexOf('/groups/g1/transitiveMembers') === 0) return json({ value: USERS });
  const year = /\/items\/[^/:]+:\/연수\/(\d{4})학년도(\?|$)/.exec(u);
  if (year) return json({ id: 'tr-year', name: `${year[1]}학년도`, webUrl: 'https://example.com', folder: { childCount: 3 } });
  if (/\/items\/[^/:]+:\/연수(\?|$)/.test(u)) return json({ id: 'tr-root', name: '연수', webUrl: 'https://example.com', folder: { childCount: 1 } });
  if (u.indexOf('/items/tr-root/children') >= 0) return json({ value: [{ id: 'tr-year', name: `${TRAININGS[0].year}학년도`, folder: { childCount: 3 } }] });
  if (u.indexOf('/items/tr-year/children') >= 0) return json({ value: TRAININGS.map((t) => ({ id: t.id, name: t.id, folder: { childCount: 1 } })) });
  const kids = /\/items\/(tr-\d)\/children/.exec(u);
  if (kids)
    return json({
      value: [fileItem(`${kids[1]}-meta`, '연수.json')].concat(
        (SUBS[kids[1]] || []).map((e, i) => fileItem(`${kids[1]}-s${i}`, `제출 ${e}.json`)),
        kids[1] === 'tr-1' ? [fileItem('tr-1-ok', '확인 t0@school.kr.json', '2026-12-09T01:00:00Z')] : []
      )
    });
  const meta = /\/items\/(tr-\d)-meta\/content/.exec(u);
  if (meta) return json(TRAININGS.find((t) => t.id === meta[1]));
  if (/\/items\/[^/:]+:\/(연수\/)?담당자 요청/.test(u)) return json({ error: { code: "itemNotFound", message: "not found" } }, 404);
  return undefined;
}

export async function route(url: string, method: string, roster: ArrayBuffer, q: URLSearchParams): Promise<Response> {
  const u = decodeURIComponent(url.replace(/^https:\/\/graph\.microsoft\.com\/(v1\.0|beta)/, ''));
  if (q.get('log')) console.log('URL ' + u);
  await new Promise((r) => setTimeout(r, 30));
  if (q.get('fail') === 'all') return json({ error: { code: 'accessDenied', message: 'Access denied' } }, 403);
  if (method !== 'GET') return json({ id: 'x', name: 'x', webUrl: 'https://example.com' });
  const tr = trainingRoute(u);
  if (tr) return tr;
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
