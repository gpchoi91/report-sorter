/**
 * 2회차 g4 고침 시험(가짜 이름·가짜 드라이브·가짜 SharePoint만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R1C-7·R1F-23 반별 학생 정보 파일 권한 맞추기, R1F-16 연수증 파일 다시 맞추기
 *  - R1C-8 관리자 다시 올리기도 읽지 못한 줄이 있으면 건너뜀, R1F-17·R1U-8 어느 줄이 막는지 미리 알림
 *  - 상담 시트 덧붙인 열·다른 시트 지키기, 상담만 쓸 때는 학생 시트 문제로 막지 않음
 *  - R1U-10·R1F-15 담당자가 바뀌어도 그때 확인은 인정, U-29 본인 확인 막기
 *  - R1U-9 같은 이름 담임 안내, R1U-18 엑셀 조각 옮기기 안내, runPlan 미제출 세기, U-5·U-22 zip
 */
// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';
import { ICenterFolderDeps } from './centerFolder';
import { classLockNote, classOfDetailFile, classViewers, lockClassFiles, syncCertFiles, siteCtx, syncItemRights } from './classFileLock';
import { COUNSEL_HEAD, ICounsel, counselRows, parseCounsels } from './myClass';
import { detailSaveCheck, importDetails, readDetail, saveDetail, textWorkbook } from './myClassStore';
import { ATTEND_SHEET, readAttendRows } from './attend';
import { ITrainState, ITraining, SELF_REVIEW_MSG, TrainingStore, reviewKey, reviewsToCheck, statusOf, trustReviews } from './training';
import { EXPORT_HOMONYM_MSG, exportScope } from './studentExport';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from './config';
import { IMyName } from './names';
import { IHomeroom, IStudent, classifyPath, maskStudents } from './classify';
import { IClassResult, IPlanItem, NOTIFY_NO_HOMEROOM_MSG, moveItemToClass, notifyTeachers, runPlan } from './processor';
import { ZIP_MAX_FILES, ZipLimitError, expandZip, loadJSZip, uniqueZipPaths } from './zip';
import { Graph, IDriveItem } from './graph';
import { hyperlinkFormula } from './excelSplit';
import { syncDutyRows } from './deptSpace';
import { pickClassFolder } from './classFolder';
import { inTeamsDesktop } from './download';
import { askYearOf } from './setukAsk';
import { filesFromDrop } from '../components/folderPick';

const g0 = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

// ---------------------------------------------------------------- 가짜 SharePoint

const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const SITE = 'https://s';

interface IFakeFile {
  id: string;
  name: string;
  unique?: boolean;
  roles?: { PrincipalId: number; Member?: { Email?: string; PrincipalType?: number; LoginName?: string } }[];
  by?: string;
}

function fakeSp(opts: { files: IFakeFile[]; folder404?: boolean; deny?: boolean; failEnsure?: string }): { d: ICenterFolderDeps; log: string[] } {
  const log: string[] = [];
  let uid = 100;
  const byItem = (p: string): IFakeFile | undefined => {
    const m = /items\((\w+)\)/.exec(p);
    return m ? opts.files.find((f) => f.id === m[1]) : undefined;
  };
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      if (p.indexOf('/children') >= 0)
        return {
          value: opts.files.map((f) => ({
            id: f.id,
            name: f.name,
            file: {},
            createdBy: f.by ? { user: { email: f.by } } : undefined,
            sharepointIds: { siteUrl: SITE, listId: 'L', listItemId: f.id }
          }))
        } as unknown as T;
      if (opts.folder404) throw status(404);
      return { id: 'FOLDER' } as unknown as T;
    },
    sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
      if (m !== 'GET') {
        if (opts.deny) throw status(403);
        if (p === 'web/ensureuser') {
          const mail = String((body as { logonName: string }).logonName).split('|').pop();
          if (mail === opts.failEnsure) throw status(404);
          log.push(`ensure ${mail}`);
          return { Id: uid++ } as unknown as T;
        }
        log.push(`${m} ${p}`);
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      const k = /getbytype\((\d)\)/.exec(p);
      if (k) return { Id: Number(k[1]) * 10 } as unknown as T;
      const f = byItem(p);
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: !!(f && f.unique) } as unknown as T;
      if (p.indexOf('/roleassignments?') >= 0) return { value: (f && f.roles) || [] } as unknown as T;
      return {} as unknown as T;
    }
  };
  return { d, log };
}

const person = (id: number, email: string): { PrincipalId: number; Member: { Email: string; PrincipalType: number } } => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1 } });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

describe('R1C-7·R1F-23 반별 학생 정보 파일은 그 반 담임·관리자만', () => {
  it('파일 이름에서 반을 읽는다', () => {
    expect(classOfDetailFile('학생 상세 1-2.xlsx')).toEqual({ grade: 1, cls: 2 });
    expect(classOfDetailFile('학생 상세 3-11.xlsx')).toEqual({ grade: 3, cls: 11 });
    expect(classOfDetailFile('학생 상세 4-1.xlsx')).toBeUndefined();
    expect(classOfDetailFile('메모.xlsx')).toBeUndefined();
  });
  it('담임 메일: 명단 메일 우선, 없으면 선생님 목록에서 이름이 한 분일 때만', () => {
    const hrs: IHomeroom[] = [
      { grade: 1, cls: 1, teacherName: '가담임', teacherEmail: 'GA@x' },
      { grade: 1, cls: 2, teacherName: '나담임' },
      { grade: 1, cls: 3, teacherName: '다담임' }
    ];
    const ts = [
      { name: '나담임', email: 'na@x' },
      { name: '다담임', email: 'da1@x' },
      { name: '다담임', email: 'da2@x' }
    ];
    expect(classViewers(hrs, ts, 1, 1)).toEqual(['ga@x']);
    expect(classViewers(hrs, ts, 1, 2)).toEqual(['na@x']);
    expect(classViewers(hrs, ts, 1, 3)).toBeUndefined();
    expect(classViewers(hrs, undefined, 1, 2)).toBeUndefined();
    // 담임 줄이 없는 반은 건드리지 않는다(R2C-3: 명단이 비거나 반이 빠져도 담임 권한을 지우지 않게)
    expect(classViewers(hrs, ts, 2, 1)).toBeUndefined();
  });
  it('잠기지 않은 파일: 상속을 끊고(복사 안 함) 소유자 그룹·관리자·그 반 담임만 편집', async () => {
    const { d, log } = fakeSp({ files: [{ id: '1', name: '학생 상세 1-1.xlsx' }] });
    const r = await lockClassFiles(d, LOC, 2026, ['adm@x'], () => ['ga@x']);
    expect(r).toMatchObject({ ok: true, locked: 1, fixed: 0, same: 0 });
    // 사람 id를 먼저 구한 뒤 끊는다
    expect(log.indexOf('ensure ga@x')).toBeLessThan(log.indexOf("POST web/lists(guid'L')/items(1)/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)"));
    expect(log).toContain("POST web/lists(guid'L')/items(1)/roleassignments/addroleassignment(principalid=1,roledefid=50)");
    expect(log.filter((x) => /addroleassignment\(principalid=\d+,roledefid=30\)/.test(x))).toHaveLength(2);
  });
  it('이미 잠긴 파일: 새 담임을 먼저 넣고, 그다음 예전 담임을 뺀다(앱이 넣지 않은 그룹은 둔다, R2C-4)', async () => {
    const { d, log } = fakeSp({
      files: [
        {
          id: '2',
          name: '학생 상세 1-2.xlsx',
          unique: true,
          roles: [{ PrincipalId: 1 }, person(7, 'adm@x'), person(8, 'old@x'), { PrincipalId: 9, Member: { PrincipalType: 8, LoginName: 'members' } }]
        }
      ]
    });
    const r = await lockClassFiles(d, LOC, 2026, ['adm@x'], () => ['new@x']);
    expect(r).toMatchObject({ ok: true, locked: 0, fixed: 1 });
    const add = log.findIndex((x) => /addroleassignment/.test(x));
    const del = log.findIndex((x) => /^DELETE/.test(x));
    expect(add).toBeGreaterThanOrEqual(0);
    expect(del).toBeGreaterThan(add);
    expect(log).toContain("DELETE web/lists(guid'L')/items(2)/roleassignments/getbyprincipalid(8)");
    expect(log.some((x) => /getbyprincipalid\((1|7|9)\)/.test(x))).toBe(false);
    expect(r.foreign).toBe(1);
  });
  it('넣기가 실패하면 빼기는 하지 않는다(아무도 못 여는 일이 없게)', async () => {
    const { d, log } = fakeSp({ files: [{ id: '3', name: '학생 상세 1-3.xlsx', unique: true, roles: [{ PrincipalId: 1 }, person(8, 'old@x')] }], failEnsure: 'new@x' });
    const r = await lockClassFiles(d, LOC, 2026, ['adm@x'], () => ['new@x']);
    expect(r.ok).toBe(false);
    expect(log.some((x) => /^DELETE/.test(x))).toBe(false);
  });
  it('담임 메일을 정하지 못한 반은 건드리지 않고, 반을 모르는 파일은 관리자만', async () => {
    const { d, log } = fakeSp({ files: [{ id: '4', name: '학생 상세 2-1.xlsx' }, { id: '5', name: '엉뚱한 파일.xlsx' }] });
    const r = await lockClassFiles(d, LOC, 2026, ['adm@x'], () => undefined);
    expect(r.skipped).toEqual(['2-1']);
    expect(r.unknown).toEqual(['엉뚱한 파일.xlsx']);
    expect(log.some((x) => /items\(4\)/.test(x))).toBe(false);
    expect(log.some((x) => /items\(5\)\/breakroleinheritance/.test(x))).toBe(true);
    const note = classLockNote(r)!;
    expect(note.ok).toBe(false);
    expect(note.text).toContain('2-1');
  });
  it('폴더가 아직 없으면 할 일 없음, 사이트 소유자가 아니면 한국어 까닭', async () => {
    expect((await lockClassFiles(fakeSp({ files: [], folder404: true }).d, LOC, 2026, ['adm@x'], () => [])).ok).toBe(true);
    const r = await lockClassFiles(fakeSp({ files: [{ id: '1', name: '학생 상세 1-1.xlsx' }], deny: true }).d, LOC, 2026, ['adm@x'], () => ['ga@x']);
    expect(r.ok).toBe(false);
    expect(r.error).toMatch(/소유자/);
    expect(classLockNote(r)!.text).toMatch(/다른 선생님도/);
  });
  it('관리자 메일이 없으면 아무것도 바꾸지 않는다', async () => {
    const { d, log } = fakeSp({ files: [{ id: '1', name: '학생 상세 1-1.xlsx' }] });
    const r = await lockClassFiles(d, LOC, 2026, [], () => ['ga@x']);
    expect(r.ok).toBe(false);
    expect(log).toEqual([]);
  });
  it('이미 맞으면 바꾸지 않는다', async () => {
    const { d } = fakeSp({ files: [] });
    const c = await siteCtx(d, SITE);
    const f = fakeSp({ files: [{ id: '6', name: 'x', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'adm@x')] }] });
    const r = await syncItemRights(f.d, c, { listId: 'L', listItemId: '6' }, ['ADM@x']);
    expect(r).toEqual({ broke: false, fixed: false, added: [], removed: [], kept: [], grants: [7] });
    expect(f.log).toEqual([]);
  });
});

describe('R1F-16 연수증 파일: 담당자가 바뀌면 이미 잠긴 파일도 다시 맞춘다', () => {
  it('새 담당자는 넣고, 떠난 담당자는 빼고, 올린 분은 남긴다', async () => {
    const { d, log } = fakeSp({
      files: [{ id: '1', name: 'a.pdf', by: 'T@x', unique: true, roles: [{ PrincipalId: 1 }, person(7, 'old@x'), person(8, 't@x')] }]
    });
    const r = await syncCertFiles(d, 'D', 'F', ['adm@x', 'New@x']);
    expect(r).toMatchObject({ ok: true, fixed: 1 });
    expect(log).toContain("DELETE web/lists(guid'L')/items(1)/roleassignments/getbyprincipalid(7)");
    expect(log.some((x) => /getbyprincipalid\(8\)/.test(x))).toBe(false);
    expect(log.filter((x) => /^ensure/.test(x))).toEqual(['ensure adm@x', 'ensure new@x']);
  });
  it('담당자 명단이 비면 아무것도 하지 않는다', async () => {
    const { d, log } = fakeSp({ files: [{ id: '1', name: 'a.pdf' }] });
    expect((await syncCertFiles(d, 'D', 'F', [])).ok).toBe(false);
    expect(log).toEqual([]);
  });
});

// ---------------------------------------------------------------- 학생 정보 파일

const SROWS = [
  ['학년', '반', '번호', '이름', '학번', 'MS 계정', '생년월일', '학생 전화', '보호자 전화', '비고', '명단'],
  ['1', '1', '1', '가학생', '10101', '', '', '', '', '', ''],
  ['1', '1', '2', '', '', '', '', '', '', '이름 빠진 줄', '']
];
const CROWS = [COUNSEL_HEAD.concat(['후속 조치']), ['2026-05-01', '10101', '가학생', '진로', '상담 내용', '담임', '다음 주 다시']];

function fakeDrive(files: { [p: string]: ArrayBuffer }): Graph {
  return {
    getItemByPath: async (_d: string, p: string) => (files[p] ? ({ id: p, name: p.split('/').pop(), eTag: 'e1' } as IDriveItem) : undefined),
    downloadItem: async (it: IDriveItem) => files[it.id],
    ensureFolder: async (_d: string, p: string) => ({ id: p, name: p }),
    upload: async (_d: string, p: string, data: ArrayBuffer) => {
      files[p] = data;
      return { id: p, name: p.split('/').pop(), eTag: 'e1' };
    },
    call: async (_m: string, url: string, body: ArrayBuffer) => {
      const id = decodeURIComponent(/items\/(.+?)(:\/|\/content)/.exec(url)![1]);
      files[id] = body;
      return { id, name: id, eTag: 'e2' };
    }
  } as unknown as Graph;
}
const P11 = 'S/우리 반/2026학년도/학생 정보/학생 상세 1-1.xlsx';

describe('R1F-17·R1U-8 어느 줄이 저장을 막는지 미리, 상담만 쓸 때는 학생 시트 문제로 막지 않음', () => {
  it('읽지 못한 줄의 시트·줄 번호를 알려 주고, 다른 시트·학생 시트 원래 줄을 들고 있다', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    files[P11] = await textWorkbook([
      { name: '학생', rows: SROWS },
      { name: '상담', rows: CROWS },
      { name: '메모', rows: [['담임 메모'], ['학부모 면담 일정']] }
    ]);
    const r = await readDetail(fakeDrive(files), { driveId: 'd', path: 'S' }, 2026, 1, 1);
    if (r.state !== 'ok') throw new Error('읽기 실패');
    expect(r.studentUnread).toBe(1);
    expect(r.counselUnread).toBe(0);
    expect(r.unreadWhere).toEqual([expect.stringContaining("'학생' 시트 3번째 줄")]);
    expect(r.others && r.others.map((x) => x.name)).toEqual(['메모']);
    expect(r.raw && r.raw.rows).toHaveLength(3);
    expect(r.counsels[0].extra).toEqual({ '후속 조치': '다음 주 다시' });
    // 학생 넣기·고치기는 막고(어느 줄인지 함께), 상담만 쓰는 저장은 통과
    expect(() => detailSaveCheck(r, 'students')).toThrow("'학생' 시트 3번째 줄");
    expect(detailSaveCheck(r, 'counsel').state).toBe('ok');
  });
  it('상담만 저장: 학생 시트는 읽은 그대로, 덧붙인 상담 열·다른 시트도 그대로 남는다', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    files[P11] = await textWorkbook([
      { name: '학생', rows: SROWS },
      { name: '상담', rows: CROWS },
      { name: '메모', rows: [['담임 메모'], ['학부모 면담 일정']] }
    ]);
    const g = fakeDrive(files);
    const loc = { driveId: 'd', path: 'S' };
    const r = await readDetail(g, loc, 2026, 1, 1);
    if (r.state !== 'ok') throw new Error('읽기 실패');
    const more: ICounsel = { date: '2026-06-01', id: '10101', name: '가학생', kind: '생활', text: '새 상담', by: '담임' };
    await saveDetail(g, loc, 2026, 1, 1, r.students, r.counsels.concat(more), r.item, { others: r.others, raw: r.raw });
    const r2 = await readDetail(g, loc, 2026, 1, 1);
    if (r2.state !== 'ok') throw new Error('다시 읽기 실패');
    expect(r2.studentUnread).toBe(1);
    expect(r2.raw && r2.raw.rows[2][9]).toBe('이름 빠진 줄');
    expect(r2.counsels).toHaveLength(2);
    expect(r2.counsels.find((c) => c.text === '상담 내용')!.extra).toEqual({ '후속 조치': '다음 주 다시' });
    expect(r2.others && r2.others[0].rows[1]).toEqual(['학부모 면담 일정']);
  });
  it('상담 덧붙인 열은 앱 열 뒤에 다시 쓰고 다시 읽어도 같다', () => {
    const list = parseCounsels(CROWS, { keepExtra: true });
    const out = counselRows(list);
    expect(out[0]).toEqual(COUNSEL_HEAD.concat(['후속 조치']));
    expect(parseCounsels(out, { keepExtra: true })).toEqual(list);
  });
});

describe('R1C-8 관리자 다시 올리기도 읽지 못한 줄이 있는 반은 건너뛴다', () => {
  it('그 반 파일은 그대로, 다른 반은 저장', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    files[P11] = await textWorkbook([{ name: '학생', rows: SROWS }]);
    const before = files[P11];
    const { results } = await importDetails({
      graph: fakeDrive(files),
      loc: { driveId: 'd', path: 'S' },
      year: 2026,
      classes: [
        { grade: 1, cls: 1, list: [{ id: '10101', grade: 1, cls: 1, num: 1, name: '가학생' }] },
        { grade: 1, cls: 2, list: [{ id: '10201', grade: 1, cls: 2, num: 1, name: '나학생' }] }
      ]
    });
    expect(results[0].ok).toBe(false);
    expect(results[0].error).toContain('읽지 못하는 줄이 1줄');
    expect(files[P11]).toBe(before);
    expect(results[1]).toMatchObject({ ok: true });
    expect(files['S/우리 반/2026학년도/학생 정보/학생 상세 1-2.xlsx']).toBeDefined();
  });
});

describe('R4E-3 번호가 바뀐 확정 명단을 다시 올리면 출결 기록도 새 번호로', () => {
  it('학번·이름이 모두 같은 줄만 고치고 나머지 칸·줄은 그대로', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    const row = (id: string, name: string): string[] => ['1', '1', String(Number(id.slice(3))), name];
    const head = ['기록번호', '날짜', '끝 날', '학번', '이름', '구분', '종류'];
    files[P11] = await textWorkbook([
      { name: '학생', rows: [['학년', '반', '번호', '이름'], row('10104', '노가상'), row('10105', '강가상')] },
      { name: ATTEND_SHEET, rows: [head, ['k1', '2026-03-04', '2026-03-04', '10104', '노가상', '질병', '조퇴'], ['k2', '2026-03-05', '2026-03-05', '10105', '강가상', '질병', '지각'], ['k3', '2026-03-03', '2026-03-03', '10104', '떠난이', '질병', '지각']] },
      { name: '메모', rows: [['학번', '이름'], ['10104', '노가상']] }
    ]);
    const s = (num: number, name: string): { id: string; grade: number; cls: number; num: number; name: string } => ({ id: `1010${num}`, grade: 1, cls: 1, num, name });
    const graph = fakeDrive(files);
    // 전입생이 4번으로 들어와 한 칸씩 밀림
    const { results } = await importDetails({ graph, loc: { driveId: 'd', path: 'S' }, year: 2026, classes: [{ grade: 1, cls: 1, list: [s(4, '새가상'), s(5, '노가상'), s(6, '강가상')] }] });
    expect(results[0].ok).toBe(true);
    const d = await readDetail(graph, { driveId: 'd', path: 'S' }, 2026, 1, 1);
    const sheet = (n: string): string[][] => ((d.state === 'ok' && d.others) || []).filter((x) => x.name === n)[0].rows;
    expect(readAttendRows(sheet(ATTEND_SHEET)).list.map((x) => `${x.key} ${x.id} ${x.name} ${x.what}`)).toEqual(['k1 10105 노가상 조퇴', 'k2 10106 강가상 지각', 'k3 10104 떠난이 지각']);
    expect(sheet('메모')[1]).toEqual(['10104', '노가상']);
  });
});

// ---------------------------------------------------------------- 연수 확인

const T: ITraining = { id: 't1', year: 2026, deptId: 'd1', deptName: '부', no: 1, title: '연수', required: true, end: '2026-12-31', target: 'all', by: 'm', byEmail: 'm@x', at: '' };
const tstate = (by: string | undefined, email: string = 't@x'): ITrainState => ({
  t: T,
  subs: [{ email, at: '2026-05-01T00:00:00Z' }],
  oks: [{ email, at: '2026-05-02T00:00:00Z', by }],
  redos: []
});

describe('R1U-10·R1F-15 담당자가 바뀌어도 그때 확인은 인정, U-29 본인 확인은 막기', () => {
  it('지금 담당자가 아닌 분의 확인: 판 기록으로 그때 담당자였다는 판정이 있을 때만 인정(예전 담당자 꼬리표)', () => {
    const s = tstate('old@x');
    expect(reviewsToCheck(s, ['new@x']).map((x) => x.m.by)).toEqual(['old@x']);
    const ok = trustReviews(s, ['new@x'], { [reviewKey('ok', 't@x')]: 'past' });
    expect(statusOf(ok, 't@x')).toBe('ok');
    expect(ok.reviewFlags).toEqual({ 't@x': 'past' });
    expect(ok.untrustedReviews).toBeUndefined();
  });
  it('판정이 없으면(파일 본문에 담당자라고 적혀 있어도) 다시 확인 필요(R2C-2)', () => {
    const a = trustReviews(tstate('old@x'), ['new@x']);
    expect(statusOf(a, 't@x')).toBe('submitted');
    expect(a.reviewFlags).toEqual({ 't@x': 'recheck' });
    const b = trustReviews(tstate('old@x'), ['new@x'], { [reviewKey('redo', 't@x')]: 'past' });
    expect(b.reviewFlags).toEqual({ 't@x': 'recheck' });
  });
  it('본인 연수증에 본인이 쓴 확인은 담당자여도 인정하지 않는다', () => {
    const s = trustReviews(tstate('m@x', 'm@x'), ['m@x']);
    expect(statusOf(s, 'm@x')).toBe('submitted');
    expect(s.reviewFlags).toEqual({ 'm@x': 'recheck' });
  });
  it('본인 확인은 파일을 쓰기 전에 막는다', async () => {
    const graph = { call: jest.fn(), getItemByPath: jest.fn() } as unknown as Graph;
    const store = new TrainingStore(graph, { driveId: 'D', folderId: 'F' }, 'C');
    await expect(store.review(T, 'M@x', 'ok', '담당', '', '', { email: 'm@x', role: 'manager' })).rejects.toThrow(SELF_REVIEW_MSG);
    expect((graph as unknown as { call: jest.Mock }).call).not.toHaveBeenCalled();
  });
});

// ---------------------------------------------------------------- 학생 정보 엑셀 받기

describe('R1U-9 같은 이름이라 담임 반을 정하지 못하면 그 까닭을 따로', () => {
  it('명단에 메일 없는 같은 이름 담임 → homonym', () => {
    const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'boss@school.test' };
    const data = {
      homerooms: [{ grade: 1, cls: 3, teacherName: '다담임' }],
      me: { id: 'x', displayName: '다담임', mail: 'da1@school.test', userPrincipalName: 'da1@school.test' },
      settings: {}
    } as unknown as IAppData;
    const who: IMyName = { name: '다담임', base: '다담임', unknown: true, homonyms: ['다담임'] };
    expect(exportScope(cfg, data, who)).toEqual({ kind: 'none', why: EXPORT_HOMONYM_MSG, homonym: true });
  });
});

// ---------------------------------------------------------------- 올리기

const hrs: IHomeroom[] = [
  { grade: 1, cls: 1, teacherName: '가담임', teacherEmail: 'ga@school.test' },
  { grade: 1, cls: 2, teacherName: '나담임', teacherEmail: 'na@school.test' }
];
const studs: IStudent[] = [
  { grade: 1, cls: 1, num: 1, name: '가학생' },
  { grade: 1, cls: 2, num: 1, name: '다학생' }
];

describe('R1U-18 엑셀 조각을 다른 반으로 옮길 때 원래 반·새 반을 적는다', () => {
  it('"그 반" 대신 반 이름', () => {
    const it0: IPlanItem = { id: 'i', source: 'x.xlsx', fileName: 'x.xlsx', data: new ArrayBuffer(1), grade: 1, cls: 1, students: [studs[0]], reason: 'excel' };
    const moved = moveItemToClass(it0, { grade: 1, cls: 2 }, studs);
    expect(moved.note).toContain('엑셀에서 1학년 1반 학생 줄');
    expect(moved.note).toContain('1학년 2반 폴더에 올려도');
    expect(moved.note).not.toContain('그 반');
  });
});

describe('미제출 세기: 다른 반 파일에 섞인 학생은 제 반에서 낸 것으로 치지 않는다', () => {
  it('1반 학생이 2반 파일에만 있으면 1반 미제출 기록에 남는다', async () => {
    const missWrites: string[] = [];
    const g = {
      getItemByPath: async (_d: string, p: string) => (p.endsWith('참여기록.xlsx') ? { id: 'log', name: 'log', webUrl: 'u' } : undefined),
      listChildren: async () => [],
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'folder' }),
      upload: async (_d: string, p: string, data: ArrayBuffer) => {
        missWrites.push(p);
        return { id: p, name: p.split('/').pop(), webUrl: 'u', size: data.byteLength };
      },
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'],
      addTableColumn: async () => undefined,
      call: async () => ({ value: [] }),
      addTableRows: async () => undefined
    } as unknown as Graph;
    const item: IPlanItem = { id: 'i', source: 's.hwp', fileName: 's.hwp', data: new ArrayBuffer(1), grade: 1, cls: 2, students: [studs[0], studs[1]], reason: 'id' };
    const me = { id: 'm', displayName: '선생님', mail: 'me@school.test', userPrincipalName: 'me@school.test' } as unknown as IAppData['me'];
    const r = await runPlan([item], { graph: g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '독서', homerooms: hrs, me, missing: [studs[0], studs[1]], onLog: () => undefined });
    expect(r.map((x) => `${x.grade}-${x.cls}`).sort()).toEqual(['1-1', '1-2']);
  });
});

describe('U-5·U-22 zip 한도와 같은 경로', () => {
  it('같은 경로는 번호를 붙여 모두 넣는다(대소문자 무시)', () => {
    const out = uniqueZipPaths([{ path: 'a/보고서.hwp' }, { path: 'A/보고서.HWP' }, { path: 'a/보고서.hwp' }, { path: 'b' }, { path: 'b' }]);
    expect(out.map((x) => x.path)).toEqual(['a/보고서.hwp', 'A/보고서 (2).HWP', 'a/보고서 (3).hwp', 'b', 'b (2)']);
  });
  it('파일이 너무 많은 zip은 풀지 않고 까닭을 알린다', async () => {
    const JSZip = await loadJSZip();
    const z = new JSZip();
    for (let i = 0; i <= ZIP_MAX_FILES; i++) z.file(`f${i}.txt`, '');
    const data = await z.generateAsync({ type: 'arraybuffer' });
    await expect(expandZip('많음.zip', data)).rejects.toBeInstanceOf(ZipLimitError);
    await expect(expandZip('많음.zip', data)).rejects.toThrow(/나눠서 압축/);
  });
});

// ---------------------------------------------------------------- 2회차 중간 줄(area-1·area-3)


describe('U-10 띄어쓰기·5자리 숫자는 명단에 있을 때만 학번', () => {
  const roster: IStudent[] = [{ grade: 1, cls: 2, num: 3, name: '가학생' }];
  it('명단에 없는 5자리 숫자(금액 등)·띄어 쓴 숫자는 학생으로 보지 않는다', () => {
    expect(classifyPath('회비 30520원 영수증.pdf', roster).reason).toBe('none');
    expect(classifyPath('1 2 9 보고서.hwp', roster).reason).toBe('none');
    expect(classifyPath('보고서 30520.hwp', roster).reason).toBe('none');
    expect(classifyPath('30520원.pdf', roster).reason).toBe('none');
  });
  it('이름 맨 앞 5자리·Forms 계정 모양은 명단 밖이어도 학번(확인 표시)', () => {
    expect(classifyPath('10120 전학생.hwp', roster).reason).toBe('id-unknown');
    expect(classifyPath('과제/10120_보고서.hwp', roster).reason).toBe('id-unknown');
    expect(classifyPath('26_10120@school.kr 보고서.hwp', roster).reason).toBe('id-unknown');
  });
  it('명단에 있으면 그대로, 하이픈 구분은 명단 밖이어도 학번', () => {
    expect(classifyPath('10203 보고서.hwp', roster)).toMatchObject({ reason: 'id', grade: 1, cls: 2 });
    expect(classifyPath('1-2-9 보고서.hwp', roster).reason).toBe('id-unknown');
  });
});

describe('U-18 Copilot에 보내는 글에서 학생 가리기', () => {
  it('학번·이름을 가린다', () => {
    const out = maskStudents('10415 가학생 보고서.hwp, 1-4-15_가학생.pdf, 1학년 4반 15번 가학생', [{ name: '가학생' }]);
    expect(out).not.toMatch(/10415|가학생|1-4-15|15번/);
    expect(out).toContain('보고서.hwp');
  });
});

describe('U-21 링크 수식에서 %25를 풀지 않는다', () => {
  it('한글만 풀고 %25는 그대로', () => {
    const f = hyperlinkFormula('https://x.test/a/%EA%B0%80%2550.pdf')!;
    expect(f).toContain('/a/가%2550.pdf');
  });
});

describe('U-34 이메일 없는 같은 이름 두 분은 줄 두 개', () => {
  it('합치지 않는다', () => {
    const rows = syncDutyRows([{ id: 'r1', name: '가선생', work: '교무' }], [
      { name: '가선생', email: '' },
      { name: '가선생', email: '' }
    ] as never);
    expect(rows).toHaveLength(2);
    expect(syncDutyRows(rows, [{ name: '가선생', email: '' }, { name: '가선생', email: '' }] as never)).toHaveLength(2);
  });
});

describe('U-14 같은 반 폴더가 여럿이면 가장 나중에 만든 것', () => {
  it('만든 때가 있으면 그것으로, 없으면 이름순', () => {
    const hr = { grade: 1, cls: 4, teacherName: '새담임' };
    const names = ['104(가옛날)', '104(하옛날)'];
    expect(pickClassFolder(names, hr, true)).toBe('104(하옛날)');
    expect(pickClassFolder(names, hr, true, { '104(가옛날)': '2026-09-01T00:00:00Z', '104(하옛날)': '2026-03-01T00:00:00Z' })).toBe('104(가옛날)');
  });
});

describe('U-12 담임 명단에 없는 반은 결과에 남긴다', () => {
  it('말없이 넘기지 않는다', async () => {
    const r: IClassResult = { grade: 3, cls: 9, uploaded: 1, students: [], notified: false, errors: [] };
    await notifyTeachers({ graph: {} as Graph, homerooms: hrs, me: { id: 'm', displayName: '나', userPrincipalName: 'me@x' }, onLog: () => undefined }, [{ activity: '독서', results: [r] }]);
    expect(r.errors).toEqual([NOTIFY_NO_HOMEROOM_MSG]);
  });
});

describe('U-23 Teams 데스크톱 알아보기', () => {
  it('Teams/ 가 들어 있으면', () => {
    expect(inTeamsDesktop('Mozilla/5.0 (Windows NT 10.0) Teams/24.1 Chrome/120')).toBe(true);
    expect(inTeamsDesktop('Mozilla/5.0 (Windows NT 10.0) Chrome/120 Safari/537.36')).toBe(false);
  });
});

describe('C-9 세특 부탁 학년도는 적어 둔 명단 학년도', () => {
  it('2월에 만든 부탁도 year가 있으면 그 학년도', () => {
    const id = '20270210-090000-10101-abcd';
    expect(askYearOf({ id, year: 2027 })).toBe(2027);
  });
});

describe('U-16 끌어 놓기: 폴더 항목을 못 얻은 것은 파일로, 못 읽은 폴더는 알림', () => {
  it('섞여도 빠지지 않는다', async () => {
    const f1 = { name: 'a.hwp' } as File;
    const f2 = { name: 'b.hwp' } as File;
    const badDir = { isFile: false, isDirectory: true, name: 'd', fullPath: '/d', createReader: () => ({ readEntries: (_ok: unknown, fail: (e: unknown) => void) => fail(new Error('x')) }) };
    const dt = {
      items: [
        { kind: 'file', webkitGetAsEntry: () => null, getAsFile: () => f1 },
        { kind: 'file', webkitGetAsEntry: () => ({ isFile: true, isDirectory: false, name: 'b.hwp', fullPath: '/b.hwp', file: (ok: (f: File) => void) => ok(f2) }), getAsFile: () => f2 },
        { kind: 'file', webkitGetAsEntry: () => badDir, getAsFile: () => null }
      ],
      files: []
    } as unknown as DataTransfer;
    const failed: string[] = [];
    const out = await filesFromDrop(dt, failed);
    expect(out.map((f) => f.name)).toEqual(['a.hwp', 'b.hwp']);
    expect(failed).toEqual(['d/']);
  });
});
