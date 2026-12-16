// 검토 8회차 고침(I1, I2, I3, I8, I9, I10, I11, I13) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as fs from 'fs';
import * as path from 'path';
import { LEGACY_CONFIG_VALUES, isLegacyHistory } from './config';
import { rosterYearFor } from './clubRoster';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { NO_SETTINGS_FOLDER_TEXT, ROSTER_RUNBOOK_VERSION, ROSTER_WAIT_TEXT, SETTINGS_UNREADABLE_TEXT, rosterPastLines, taskErrorText } from './graphRunner';
import { midEnrollBlock, midSenCheck, msAccountYear, uploadEnrollYears } from './midYear';
import { rosterSwitchedTo, rosterYearOf } from './myClass';
import { planSenCarry, readStudents, senCarryText } from './newYear';
import { INyHistory, rollbackTarget, unfinished, withHistory } from './newYearApply';
import { APP_VERSION } from './version';
import { YEAR_STEPS } from './yearChecklist';

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
const cur = [
  HEAD,
  ['10101', '1', '1', '1', '가람', '26_10101@x.kr', 'senA', '', ''],
  ['10102', '1', '1', '2', '나래', '26_10102@x.kr', 'senB', '', ''],
  ['10103', '1', '1', '3', '다솜', '26_10103@x.kr', 'senC', '', '']
];
const sheetOf = (yy: string): string[][] => [
  HEAD,
  ['20201', '2', '2', '1', '가람', `${yy}_20201@x.kr`, '', '', ''],
  ['20202', '2', '2', '2', '나래', `${yy}_20202@x.kr`, '', '', ''],
  ['20203', '2', '2', '3', '다솜', '', '', '', '']
];
const done = (year: number, parts: string[]): { year: number; status: string; parts: string[]; backups: never[] } => ({ year, status: 'done', parts, backups: [] });

describe('I1 학기 중 다시 올리기: 정당한 관리자를 막지 않는다', () => {
  it('기록 없음 + 수강 학년도가 지난해 + 6월: 올린 학년도만 보면 통과(지금 수강 시트 학년도로 막는 것은 9회차 J1)', () => {
    const ry = rosterYearOf([], 2027, new Date(2027, 5, 10), 2026);
    expect(ry.stale).toBe(2026);
    expect(ry.guess).toBeUndefined();
    expect(midEnrollBlock(2027, ry, [2027])).toBeUndefined();
    expect(midEnrollBlock(2027, ry, [])).toBeUndefined();
    // 학년도만 맞춘다: 올린 수강 시트 학년도가 다르거나 다른 학년도를 고르면 막음
    expect(midEnrollBlock(2027, ry, [2026])).toContain('2026학년도');
    expect(midEnrollBlock(2026, ry, [])).toContain('2027학년도를 골랐을 때만');
  });
  it('기록 없음 + 수강 학년도 비어 있음 + 3월: 센스쿨 계정은 막지 않고 확인만 받는다', () => {
    const ry = rosterYearOf([], 2027, new Date(2027, 2, 10), undefined);
    expect(ry).toEqual({ year: 2027, stale: 2026, guess: true });
    const r = midSenCheck(2027, ry);
    expect(r.block).toBeUndefined();
    expect(r.warn).toContain('확인란');
    expect(midEnrollBlock(2027, ry)).toBeUndefined();
  });
  it('짐작 stale이어도 MS 계정 앞자리가 올해면 그냥 통과, 지난해면 막는다', () => {
    const ry = rosterYearOf([], 2027, new Date(2027, 3, 1), undefined);
    expect(msAccountYear(sheetOf('27'))).toBe(2027);
    expect(midSenCheck(2027, ry, msAccountYear(sheetOf('27')))).toEqual({});
    expect(midSenCheck(2027, ry, msAccountYear(sheetOf('26'))).block).toContain('MS 계정 앞자리가 아직 2026학년도');
  });
  it('새 학년도 명단 바꾸기 기록이 있으면 막지 않는다(2월에 바꾼 뒤 3월)', () => {
    const ry = rosterYearOf([done(2027, ['학생 명단'])], 2027, new Date(2027, 2, 10), 2026);
    expect(ry).toEqual({ year: 2027 });
    // 화면은 바꾼 기록(switched)을 함께 넘긴다(검토 11회차 L6: 기록이 없으면 앞자리 26은 막음)
    expect(midSenCheck(2027, { ...ry, switched: rosterSwitchedTo([done(2027, ['학생 명단'])], 2027) }, msAccountYear(sheetOf('26')))).toEqual({});
    expect(midEnrollBlock(2027, ry, [2027])).toBeUndefined();
  });
  it('명단이 정말 지난 학년도면(기록이 지난해) 센스쿨 계정을 막는다', () => {
    const ry = rosterYearOf([done(2026, ['학생 명단'])], 2027, new Date(2027, 2, 10), 2026);
    expect(ry).toEqual({ year: 2027, stale: 2026 });
    expect(midSenCheck(2027, ry).block).toContain('새 학년도 학생 명단을 먼저 바꿔 주세요');
    expect(midSenCheck(2027, ry, msAccountYear(sheetOf('26'))).block).toContain('2026학년도');
    // 수강은 그래도 막지 않음
    expect(midEnrollBlock(2027, ry, [2027])).toBeUndefined();
  });
  it('MS 계정 앞자리가 갈리면 판단하지 않고, 수강 학년도 칸을 읽는다', () => {
    const mixed = [HEAD, ['1', '1', '1', '1', '가', '26_10101@x.kr'], ['1', '1', '1', '2', '나', '27_10102@x.kr']];
    expect(msAccountYear(mixed)).toBeUndefined();
    expect(msAccountYear([HEAD])).toBeUndefined();
    const en = [
      ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '개설강의실'],
      ['2027', '1', '1', '1', '1', '가람', '101'],
      ['', '1', '1', '1', '2', '나래', '102']
    ];
    expect(uploadEnrollYears(en)).toEqual([2027]);
    expect(uploadEnrollYears([['아무것']])).toEqual([]);
  });
});

describe('I2 지난 학번·지난 계정은 값이 한 명이라도 있을 때만 빈 학생을 새로 온 학생으로 본다', () => {
  it('빈 양식 그대로(머리글만): 이름과 지난 학년으로 찾는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 학번', '지난 계정'],
      ['20201', '2', '2', '1', '가람', '', '', ''],
      ['20202', '2', '2', '2', '나래', '', '', '']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.carried).toBe(2);
    expect(c.byName).toBe(2);
  });
  it('한 명이라도 적으면 빈 학생은 이름으로 찾지 않는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 학번', '지난 계정'],
      ['20201', '2', '2', '1', '가람', '', '10101', ''],
      ['20202', '2', '2', '2', '나래', '', '', '']
    ]).list;
    const c = planSenCarry(cur, up, false);
    expect(c.senOf(up[0])).toBe('senA');
    expect(c.senOf(up[1])).toBe('');
    expect(c.byName || 0).toBe(0);
  });
});

describe('I3 센스쿨 이어받기 미리 보기 문구', () => {
  it('이름으로만 찾은 수를 이어받은 수와 함께 알리고 지난 학번 열을 권한다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정'],
      ['20201', '2', '2', '1', '가람', ''],
      ['20202', '2', '2', '2', '나래', '26_10102@x.kr']
    ]).list;
    const t = senCarryText(planSenCarry(cur, up, false))!;
    expect(t.startsWith('센스쿨 계정 2명 이어받음, 1명 비워짐. 이어받은 2명 가운데 1명은 이름과 지난 학년으로만 찾았습니다. 정확히 하려면 모든 학생의 \'지난 학번\' 열을 채워 다시 올려 주세요(한 명이라도 적으면 \'지난 학번\'이 빈 학생은 새로 온 학생으로 봅니다).')).toBe(true);
  });
  it('이름으로 찾은 학생이 없으면 그 문장을 넣지 않는다', () => {
    const up = readStudents([
      ['학번', '학년', '반', '번호', '이름', 'MS 계정'],
      ['20202', '2', '2', '2', '나래', '26_10102@x.kr']
    ]).list;
    expect(senCarryText(planSenCarry(cur, up, false))).not.toContain('이름과 지난 학년으로만');
  });
});

describe('I8 실행기 결과: 이번 실행이 예전 기록으로 한 번 더 보이지 않는다', () => {
  const st = (x: string): string => x.slice(0, 10);
  it('명단 대기 결과의 맨 앞 기록(같은 알림)은 건너뛴다', () => {
    const lines = rosterPastLines(
      {
        at: '2027-02-10T20:00:05Z',
        waitNewYear: true,
        history: [
          { at: '2027-02-03T20:00:01Z', note: 'newYearRoster' },
          { at: '2027-01-20T20:00:00Z', added: ['20301 가람'], removed: [] }
        ]
      },
      st
    );
    expect(lines).toEqual(['예전 2027-01-20: 넣음 20301 가람 / 뺌 없음']);
  });
  it('맨 앞 기록 시각이 결과 시각과 같으면 건너뛰고, 다른 기록은 보인다', () => {
    const r = {
      at: '2027-03-02T20:00:30Z',
      added: [],
      removed: [],
      history: [
        { at: '2027-03-02T20:00:02Z', added: [], removed: [] },
        { at: '2027-03-01T20:00:00Z', note: 'settingsUnreadable' }
      ]
    };
    expect(rosterPastLines(r, st)).toEqual([`예전 2027-03-01: ${SETTINGS_UNREADABLE_TEXT}`]);
    // 이번 결과와 시각도 알림도 다르면 맨 앞부터 보인다
    expect(rosterPastLines({ at: '2027-03-09T20:00:00Z', history: r.history }, st)).toHaveLength(2);
    expect(rosterPastLines({ waitNewYear: true, history: [{ at: '2027-02-01T00:00:00Z', note: 'newYearRoster' }, { at: '2027-01-01T00:00:00Z', note: 'newYearRoster' }] }, st)).toEqual([
      `예전 2027-01-01: ${ROSTER_WAIT_TEXT}`
    ]);
  });
});

describe('I9 실행기: 설정 못 읽음 기록은 한 번만, 설정 폴더 없음은 따로', () => {
  const ps = graphRunbookScript();
  const tr = ps.slice(ps.indexOf('function Task-Roster'), ps.indexOf('if ($ry -gt $year)'));
  it('Roster-Year는 설정 폴더 id가 없으면 -2', () => {
    const ry = ps.slice(ps.indexOf('function Roster-Year'), ps.indexOf('function Task-Roster'));
    expect(ry).toContain('if (-not $script:cfg.settingsFolderId) { return -2 }');
  });
  it('앞 기록이 같은 알림이면 새 줄을 더하지 않는다', () => {
    expect(tr).toContain("if ($ry -eq -2) { $note = 'noSettingsFolder'; $why = 'no settings folder' }");
    expect(tr).toContain("if ($prevH.Count -eq 0 -or [string]$prevH[0].note -ne $note) { [void]$hist.Add(@{ at = (IsoNow); note = $note; added = @(); removed = @() }) }");
    expect(tr).toContain('error = $why');
    expect((tr.match(/\[void\]\$hist\.Add\(@\{ at = \(IsoNow\)/g) || []).length).toBe(1);
  });
  it('설정 폴더 없음은 한국어로 따로 안내한다', () => {
    expect(taskErrorText('no settings folder')).toBe(NO_SETTINGS_FOLDER_TEXT);
    expect(NO_SETTINGS_FOLDER_TEXT).toContain('앱 설정 폴더가 실행기에 저장되어 있지 않아 학생 명단을 맞추지 않았습니다');
    expect(NO_SETTINGS_FOLDER_TEXT).toContain("'자동 작업 다시 준비하기'를 눌러 주세요");
    expect(rosterPastLines({ history: [{ at: '2027-03-01T00:00:00Z', note: 'noSettingsFolder' }] }, (x) => x.slice(0, 10))).toEqual([`예전 2027-03-01: ${NO_SETTINGS_FOLDER_TEXT}`]);
    expect(taskErrorText('settings unreadable')).toContain('편의 기능 설정.json');
  });
});

describe('I10 실행기 버전(10회차 K1부터 v17, 2.4.x 권한 명단 v19~v23, 정식 이름 v24)', () => {
  it('학생 명단 맞추기와 실행 프로그램은 24이고 체크리스트가 명단 맞추기 버전을 말한다', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(26);
    expect(ROSTER_RUNBOOK_VERSION).toBe(24);
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).not.toContain('v14');
    expect(all).not.toContain('v15');
    // 2회차 인수인계: '자동 작업 다시 준비하기'는 지금 실행 프로그램 버전을 말하고, 명단 맞추기는 'v17부터'로 말한다
    expect(all).toContain(`(v${GRAPH_RUNBOOK_VERSION})`);
    // 9회차 g1: 정식 이름 때문에 명단 맞추기도 v24가 되어 두 버전이 같아졌다('(v24)'는 실행 프로그램 쪽 글).
    expect(all).toContain(`v${ROSTER_RUNBOOK_VERSION}부터`);
    expect(graphRunbookScript()).toContain(`RS_RUNBOOK_VERSION=${GRAPH_RUNBOOK_VERSION}`);
  });
});

describe('I11 앱 버전이 네 곳에서 같다', () => {
  it('package.json·package-lock.json·package-solution.json·version.ts', () => {
    const read = <T>(f: string): T => JSON.parse(fs.readFileSync(path.join(__dirname, '../../../..', f), 'utf8')) as T;
    const pkg = read<{ version: string }>('package.json');
    const lock = read<{ version: string; packages: { '': { version: string } } }>('package-lock.json');
    const sol = read<{ solution: { version: string; features?: { version: string }[] } }>('config/package-solution.json');
    // 버전 숫자를 박아 두지 않는다(9회차 R9F-1): 다음 버전으로 올릴 때 네 곳이 같기만 하면 통과
    expect(APP_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    expect(pkg.version).toBe(APP_VERSION);
    expect(lock.version).toBe(APP_VERSION);
    expect(lock.packages[''].version).toBe(APP_VERSION);
    expect(sol.solution.version).toBe(`${APP_VERSION}.0`);
    (sol.solution.features || []).forEach((f) => expect(f.version).toBe(`${APP_VERSION}.0`));
  });
});

describe('I13 예전 파일을 바꾼 기록은 되돌리기·이어 하기·명단 학년도에서 뺀다', () => {
  const legacy = LEGACY_CONFIG_VALUES.filter((v) => /\.xlsx$/i.test(v))[0];
  const lname = legacy.slice(legacy.lastIndexOf('/') + 1);
  const ldir = legacy.slice(0, legacy.lastIndexOf('/'));
  const url = (dir: string, name: string): string => `https://x.example/sites/s/Shared Documents/${encodeURI(`${dir}/${name}`)}`;
  const entry = (at: string, year: number, target: { name: string; webUrl: string }, x: Partial<INyHistory> = {}): INyHistory => ({
    at,
    by: '나',
    year,
    parts: ['학생 명단'],
    status: 'done',
    backups: [{ kind: 'roster', driveId: 'd', id: `b${at}`, name: '보관본.xlsx', webUrl: 'u', target: { driveId: 'd', id: 'f', ...target } }],
    ...x
  });
  const old = entry('2027-02-20T00:00:00Z', 2027, { name: lname, webUrl: url(ldir, lname) });
  const now = entry('2026-03-02T00:00:00Z', 2026, { name: '대진고 학생 통합 자료.xlsx', webUrl: url('18. 설정/01. 학교 자료', '대진고 학생 통합 자료.xlsx') });
  it('예전 파일 기록을 알아본다(옛 통합 자료 폴더의 같은 이름 파일도)', () => {
    expect(isLegacyHistory(old)).toBe(true);
    expect(isLegacyHistory(now)).toBe(false);
    const oldFolder = LEGACY_CONFIG_VALUES.filter((v) => /대진고 학생 통합 자료\.xlsx$/.test(v))[0];
    const od = oldFolder.slice(0, oldFolder.lastIndexOf('/'));
    expect(isLegacyHistory(entry('2027-01-01T00:00:00Z', 2027, { name: '대진고 학생 통합 자료.xlsx', webUrl: url(od, '대진고 학생 통합 자료.xlsx') }))).toBe(true);
  });
  it('되돌리기·이어 하기 대상으로 내놓지 않는다', () => {
    expect(rollbackTarget([old, now])).toBe(now);
    expect(rollbackTarget([old])).toBeUndefined();
    expect(unfinished([{ ...old, status: 'running' }])).toBeUndefined();
    expect(unfinished([{ ...now, status: 'running' }])).toBeDefined();
  });
  it('명단 학년도(rosterYearOf·설정 표시)에 쓰지 않는다', () => {
    const settings = { newYear: { history: [old, now] } } as never;
    expect(rosterYearFor({ settings }, new Date(2027, 1, 25))).toEqual({ year: 2026 });
    const saved = withHistory({} as never, [old, now]) as { newYear: { rosterYear?: number } };
    expect(saved.newYear.rosterYear).toBe(2026);
  });
});
