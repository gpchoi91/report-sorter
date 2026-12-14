// 검토 7회차 고침(H1, H3, H5, H6, H11, H13) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { DEFAULT_CONFIG, resolveConfiguredFile } from './config';
import { friendlyError } from './graph';
import { graphRunbookScript } from './graphRunbook';
import { midEnrollBlock, midSenCheck } from './midYear';
import { droppedStudentColumns, planSenCarry, readStudents, senCarryText } from './newYear';
import { DEFAULT_HEADERS } from './newYearTemplate';
import { clearScheduleCache, loadSchedule } from './scheduleSource';

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
const cur = [
  HEAD,
  ['10101', '1', '1', '1', '가람', '26_10101@x.kr', 'senA', '', ''],
  ['10102', '1', '1', '2', '나래', '26_10102@x.kr', 'senB', '', ''],
  ['10103', '1', '1', '3', '다솜', '26_10103@x.kr', 'senC', '', '']
];

describe('H1 지난 학번·지난 계정 열이 있으면 빈 칸 학생은 이름으로 찾지 않는다', () => {
  it('지난 학번 칸이 빈 학생(전입생)은 이름이 같아도 이어받지 않는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 학번'],
      ['20201', '2', '2', '1', '가람', '', '10101'],
      ['20202', '2', '2', '2', '나래', '', '']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.senOf(up[0])).toBe('senA');
    expect(c.senOf(up[1])).toBe('');
    expect(c.byName || 0).toBe(0);
  });

  it('열 머리글만 있고 칸이 모두 비면 이름으로 찾는다(검토 8회차 I2)', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 계정'],
      ['20201', '2', '2', '1', '가람', '', ''],
      ['20202', '2', '2', '2', '나래', '', '']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.carried).toBe(2);
    expect(c.byName).toBe(2);
  });

  it('열이 없으면 이름으로 찾고, 그 수를 따로 알린다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정'],
      ['20201', '2', '2', '1', '가람', ''],
      ['20202', '2', '2', '2', '나래', '26_10102@x.kr']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.carried).toBe(2);
    expect(c.byName).toBe(1);
    expect(senCarryText(c)).toContain('명은 이름과 지난 학년으로만 찾았습니다.');
  });
});

describe('H11 학생 빈 양식의 지난 학번·지난 계정', () => {
  it('빈 양식에는 있고, 학생 시트로 넘어가지 않는 열로 알리지 않는다', () => {
    expect(DEFAULT_HEADERS.student).toEqual(expect.arrayContaining(['지난 학번', '지난 계정']));
    const rows = [
      ['학번', '학년', '반', '번호', '이름', '지난 학번', '지난 계정'],
      ['20201', '2', '2', '1', '가람', '10101', '26_10101@x.kr']
    ];
    expect(droppedStudentColumns(rows, HEAD)).toEqual([]);
  });
});

describe('H5 명단이 지난 학년도로 확실하면 학기 중 센스쿨 올리기를 막는다(수강은 8회차 I1부터 막지 않음)', () => {
  it('확실한 stale이면 새 학년도 명단을 먼저 바꾸라고 한다', () => {
    const t = midSenCheck(2027, { year: 2027, stale: 2026 }).block;
    expect(t).toContain('2026학년도');
    expect(t).toContain('새 학년도 학생 명단을 먼저 바꿔 주세요');
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 })).toBeUndefined();
  });
  it('같은 학년도 명단이면 막지 않는다', () => {
    expect(midEnrollBlock(2027, { year: 2027 })).toBeUndefined();
    expect(midSenCheck(2027, { year: 2027 })).toEqual({});
  });
});

describe('H3 실행기: 앱 설정을 읽지 못하면 학생 명단을 맞추지 않는다', () => {
  it('Roster-Year는 읽기 실패에 -1, Task-Roster는 settings unreadable로 멈춘다', () => {
    const ps = graphRunbookScript();
    const ry = ps.slice(ps.indexOf('function Roster-Year'), ps.indexOf('function Task-Roster'));
    expect(ry).toContain('if ($st.missing) { return 0 }');
    expect(ry).toContain('} catch { return -1 }');
    const tr = ps.slice(ps.indexOf('function Task-Roster'));
    const stop = tr.indexOf("$why = 'settings unreadable'");
    expect(stop).toBeGreaterThan(0);
    expect(tr.indexOf('if ($ry -lt 0)')).toBeLessThan(stop);
    expect(stop).toBeLessThan(tr.indexOf('if ($ry -gt $year)'));
  });
});

describe('H6 시간표 캐시는 학생 통합 자료 링크가 바뀌면 새로 읽는다', () => {
  const cfg = { ...DEFAULT_CONFIG, scheduleFilePath: '' };
  const g = {
    resolveShare: async () => {
      throw Object.assign(new Error('x'), { status: 500 });
    },
    getItemByPath: async () => {
      throw Object.assign(new Error('x'), { status: 500 });
    }
  } as never;
  afterEach(() => clearScheduleCache());

  it('같은 자리면 같은 읽기를 쓰고, 학생 링크를 바꾸면 다시 읽는다', async () => {
    const a = { rosterDriveId: 'D0', settings: { files: { roster: 'https://x/a' } } } as never;
    const b = { rosterDriveId: 'D0', settings: { files: { roster: 'https://x/b' } } } as never;
    const p1 = loadSchedule(g, cfg, a, 1000);
    const p2 = loadSchedule(g, cfg, a, 1001);
    const p3 = loadSchedule(g, cfg, b, 1002);
    expect(p2).toBe(p1);
    expect(p3).not.toBe(p1);
    await Promise.all([p1, p3].map((p) => p.catch(() => undefined)));
  });

  it('clearScheduleCache 뒤에는 다시 읽는다', async () => {
    const a = { rosterDriveId: 'D0', settings: {} } as never;
    const p1 = loadSchedule(g, cfg, a, 1000);
    clearScheduleCache();
    const p2 = loadSchedule(g, cfg, a, 1001);
    expect(p2).not.toBe(p1);
    await Promise.all([p1, p2].map((p) => p.catch(() => undefined)));
  });
});

describe('H13 통합 자료 404 안내: 관리자와 선생님', () => {
  const g = { getItemByPath: async () => undefined } as never;
  const settings = { admins: [{ name: '관리', email: 'boss@example.kr' }] };

  it('관리자에게는 파일·연결에서 확인하라고 한다', async () => {
    const data = { rosterDriveId: 'D0', settings, me: { mail: 'Boss@example.kr' } } as never;
    const e = await resolveConfiguredFile(g, DEFAULT_CONFIG, data, 'roster').catch((x) => x as Error);
    const t = friendlyError(e);
    expect((e as { status?: number }).status).toBe(404);
    expect(t).toContain('관리 › 파일·연결에서 링크와 경로를 확인해 주세요.');
    expect(t).not.toContain('관리자에게 알려 주세요');
  });

  it('선생님에게는 지금처럼 관리자에게 알리라고 한다', async () => {
    const data = { rosterDriveId: 'D0', settings, me: { mail: 'teacher@example.kr' } } as never;
    const e = await resolveConfiguredFile(g, DEFAULT_CONFIG, data, 'roster').catch((x) => x as Error);
    expect(friendlyError(e)).toContain('관리자에게 알려 주세요.');
  });
});
