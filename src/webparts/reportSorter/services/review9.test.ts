// 검토 9회차 고침(J1~J9) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as fs from 'fs';
import * as path from 'path';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import {
  NO_SETTINGS_FOLDER_TEXT,
  ROSTER_OLD_RUNNER_TEXT,
  ROSTER_OLD_TEXT,
  ROSTER_RUNBOOK_VERSION,
  TASK_META,
  rosterPastLines,
  rosterRunBlock,
  taskErrorText
} from './graphRunner';
import { orderedSteps } from './handoverDoc';
import { mergeEnrollSheet, midEnrollBlock, uploadEnrollYears } from './midYear';
import { rosterYearOf } from './myClass';
import { senCarryText } from './newYear';
import { enrollSheetYear } from './timetable';
import { YEAR_STEPS } from './yearChecklist';

const src = (f: string): string => fs.readFileSync(path.join(__dirname, '../../../..', 'src/webparts/reportSorter', f), 'utf8');
const H = ['학년도', '학기', '학년', '반', '번호', '성명', '과목', '개설강의실'];
// 지난 학년도(2026) 수강 시트
const target = [H, ['2026', '1', '1', '1', '1', '가람', '물리', '1-1'], ['2026', '1', '1', '1', '2', '나래', '물리', '1-1'], ['2026', '1', '2', '1', '1', '다솜', '화학', '2-1']];
// 2027학년도로 올린 수강
const up = [H, ['2027', '1', '2', '1', '2', '가람', '물리', '2-1'], ['2027', '1', '1', '1', '3', '라온', '물리', '1-1']];
const blankUp = up.map((r, i) => (i ? [''].concat(r.slice(1)) : r));
const done = (year: number, parts: string[]): { year: number; status: string; parts: string[]; backups: never[] } => ({ year, status: 'done', parts, backups: [] });

describe('J1 학기 중 수강: 확실히 지난 학년도인 수강 시트에 새 학년도 학생을 섞지 않는다', () => {
  it('수강 시트 2026, 2027-03-10, 기록 없음: 막고 새 학년도 바꾸기로 안내', () => {
    const fy = enrollSheetYear(target);
    expect(fy).toBe(2026);
    const ry = rosterYearOf([], 2027, new Date(2027, 2, 10), fy);
    expect(ry).toEqual({ year: 2027, stale: 2026 });
    const why = midEnrollBlock(2027, ry, uploadEnrollYears(up), fy);
    expect(why).toContain('2026학년도');
    expect(why).toContain('새 학년도 한 번에 바꾸기');
    // 학년도 칸을 비워 올려도 막음
    expect(midEnrollBlock(2027, ry, uploadEnrollYears(blankUp), fy)).toContain('새 학년도 한 번에 바꾸기');
    // 6월이어도 수강 시트가 지난 학년도면 막음
    const june = rosterYearOf([], 2027, new Date(2027, 5, 10), fy);
    expect(midEnrollBlock(2027, june, [2027], fy)).toContain('새 학년도 한 번에 바꾸기');
  });
  it('확실한 stale에서 올린 시트가 지난 학년도여도 새 학년도 바꾸기로 안내', () => {
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 }, [2026])).toContain('새 학년도 한 번에 바꾸기');
  });
  it('짐작뿐인 stale은 통과', () => {
    const ry = rosterYearOf([], 2027, new Date(2027, 2, 10), undefined);
    expect(ry.guess).toBe(true);
    expect(midEnrollBlock(2027, ry, [2027], undefined)).toBeUndefined();
    // 10회차 K2: 수강 시트 학년도를 알고 고른 학년도보다 앞이면 짐작이어도 막는다
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026, guess: true }, [2027], 2026)).toContain('새 학년도 한 번에 바꾸기');
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026, guess: true }, [2027], undefined)).toBeUndefined();
  });
  it('새 학년도로 바꾼 뒤(수강 시트 2027)는 통과', () => {
    const ry = rosterYearOf([done(2027, ['학생 명단', '수업(수강)'])], 2027, new Date(2027, 2, 10), 2027);
    expect(ry).toEqual({ year: 2027 });
    expect(midEnrollBlock(2027, ry, [2027], 2027)).toBeUndefined();
    // 기록은 지난해인데 수강 시트만 이미 새 학년도: 시트 학년도가 stale과 다르므로 통과
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 }, [2027], 2027)).toBeUndefined();
  });
  it('학년도 칸을 비워 올리면 시트에 많은 학년도가 아니라 고른 학년도로 채운다', () => {
    const t = [H, ['2027', '1', '1', '1', '1', '가람', '물리', '1-1'], ['2026', '1', '1', '1', '2', '나래', '물리', '1-1'], ['2026', '1', '2', '1', '1', '다솜', '화학', '2-1']];
    const m = mergeEnrollSheet(t, blankUp, undefined, 2027);
    const yc = m.header.indexOf('학년도');
    const added = m.rows.filter((r) => r[5] === '라온' || (r[5] === '가람' && r[2] === '2'));
    expect(added.length).toBe(2);
    added.forEach((r) => expect(r[yc]).toBe('2027'));
    // 고른 학년도를 주지 않으면 예전처럼 많이 쓰인 값
    const old = mergeEnrollSheet(t, blankUp).rows.filter((r) => r[5] === '라온');
    expect(old[0][yc]).toBe('2026');
    // 화면은 미리 보기·저장 모두 고른 학년도를 넘기고, 읽은 수강 시트 학년도로 다시 막는다
    const ui = src('components/AdminMidYear.tsx');
    expect((ui.match(/mergeEnrollSheet\(roster\.rows, u(p!)?\.enroll!\.rows, knownRoom, year\)/g) || []).length).toBe(2);
    expect((ui.match(/enrollWhy\(u(p!)?\.enroll!\.rows, roster\.rows\)/g) || []).length).toBe(2);
  });
});

describe('J2 실행기: 새 학년도 명단으로 바꾸기 전에는 학생 명단을 맞추지 않는다', () => {
  const ps = graphRunbookScript();
  const tr = ps.slice(ps.indexOf('function Task-Roster'), ps.indexOf('$sheet = Enroll-Sheet $ef $year'));
  it('runbook이 0 < 명단 학년도 < 학년도이면 학적변동을 넣지 않고 기록은 한 줄만', () => {
    const at = tr.indexOf('if ($ry -gt 0 -and $ry -lt $year) {');
    expect(at).toBeGreaterThan(tr.indexOf('if ($ry -gt $year) {'));
    const body = tr.slice(at);
    expect(body).toContain("[string]$prevH[0].note -ne 'oldYearRoster' -or [int]$prevH[0].rosterYear -ne $ry");
    expect(body).toContain('waitOldRoster = $true');
    expect(ps.indexOf('$sheet = Enroll-Sheet $ef $year')).toBeGreaterThan(ps.indexOf('waitOldRoster = $true'));
  });
  it('버전 24(10회차 K1 뒤 9회차 정식 이름), 실행 프로그램은 24(권한 명단 판 사슬, 대체 경로 좁히기, 5회차 파일 없음·당번 보호값, 6회차 확인 전 폴더 권한은 더하기만, 7회차 상속 중 폴더 기다림)', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(25);
    expect(ROSTER_RUNBOOK_VERSION).toBe(24);
    expect(ps).toContain('RS_RUNBOOK_VERSION=25');
  });
  it('결과·예전 기록을 한국어로 보인다', () => {
    expect(ROSTER_OLD_TEXT).toBe("새 학년도 명단으로 바꾸기 전이라 학생 명단을 맞추지 않았습니다. ⚙️ 관리 › 새 학년도·학생 자료 › '🗓️ 새 학년도 한 번에 바꾸기'에서 명단을 바꾸면 다음 실행부터 맞춥니다.");
    const stamp = (x: string): string => x.slice(0, 10);
    expect(rosterPastLines({ history: [{ at: '2027-03-02T00:00:00Z', note: 'oldYearRoster' }] }, stamp)).toEqual([`예전 2027-03-02: ${ROSTER_OLD_TEXT}`]);
    // 이번 결과와 같은 알림이면 맨 앞 기록은 건너뜀
    expect(rosterPastLines({ at: '2027-03-05T00:00:00Z', waitOldRoster: true, history: [{ at: '2027-03-02T00:00:00Z', note: 'oldYearRoster' }] }, stamp)).toEqual([]);
    expect(src('components/AdminGraphRunner.tsx')).toContain('if (r.waitOldRoster) return');
  });
  it('체크리스트: 새 학년도 명단으로 바꾼 뒤에 켠다', () => {
    const c = (id: string): string => JSON.stringify(YEAR_STEPS.filter((s) => s.id === id)[0]);
    expect(c('enrollSheet')).toContain('새 학년도 명단으로 바꾼 뒤에 다시 켜고 저장합니다');
    expect(c('rosterStudents')).toContain('새 학년도 명단으로 바꾼 뒤에 다시 켜고 저장합니다');
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).toContain("결과: '새 학년도 명단으로 바꾸기 전이라 학생 명단을 맞추지 않았습니다'");
    expect(all).not.toContain('v15');
  });
});

describe('J3 예전 실행기로는 학생 명단 맞추기를 손으로도 돌리지 않는다', () => {
  it('저장된 실행 프로그램이 낮으면 막는 글', () => {
    expect(rosterRunBlock({ runbookVersion: ROSTER_RUNBOOK_VERSION - 1 })).toBe(ROSTER_OLD_RUNNER_TEXT);
    expect(rosterRunBlock({})).toBe(ROSTER_OLD_RUNNER_TEXT);
    expect(rosterRunBlock({ runbookVersion: ROSTER_RUNBOOK_VERSION })).toBeUndefined();
    expect(rosterRunBlock(undefined)).toBeUndefined();
    expect(ROSTER_OLD_RUNNER_TEXT).toBe(
      "실행기가 예전 버전이라 옛 학생 파일이나 지난 학년도 명단을 고치거나, 비고에 정식 이름을 적은 학생을 다른 학생으로 보고 줄을 더 넣을 수 있어 막았습니다. Azure 구독 소유자이면서 전역 관리자인 분이 먼저 '자동 작업 다시 준비하기'를 눌러 주세요."
    );
  });
  it("'지금 실행'·'많아도 반영하기'가 막는 글을 따른다", () => {
    const ui = src('components/AdminGraphRunner.tsx');
    expect(ui).toContain("(m.key === 'roster' && !!rosterRunWhy)");
    expect(ui).toContain('disabled={!!busy || isTestEnv() || !!rosterRunWhy}');
    expect(ui).toContain("const oldRoster = k === 'roster' ? rosterRunBlock(saved) : undefined;");
  });
});

describe('J4 되돌릴 때 순서', () => {
  const sw = YEAR_STEPS.filter((s) => s.id === 'integratedSwitch')[0];
  const cs = sw.cautions || [];
  it('주의가 맨 앞에 있고 ⑤~⑦이 고쳐졌다', () => {
    const head = cs.findIndex((c) => c.indexOf('되돌릴 때') === 0);
    expect(cs[head + 1]).toContain('되돌리기 주의');
    expect(cs[head + 1]).toContain('새 학년도 한 번에 바꾸기');
    expect(cs[head + 1]).toContain('v2.3.6으로 되돌리지 않습니다');
    expect(cs[head + 2].indexOf('되돌리기 ①')).toBe(0);
    const n = (k: string): string => cs.filter((c) => c.indexOf(`되돌리기 ${k}`) === 0)[0] || '';
    expect(n('⑤')).toContain('링크가 채워져 있으면 비웁니다');
    expect(n('⑥')).toContain('동아리·수강·센스쿨 계정');
    expect(n('⑦')).toContain('자동 작업 다시 준비하기');
    expect(n('⑦')).toContain('학생 명단 맞추기를 다시 켜고 저장합니다');
  });
  it('인수인계 문서도 같은 자료를 쓴다', () => {
    const h = orderedSteps().filter((s) => s.id === 'integratedSwitch')[0];
    expect(h.cautions).toEqual(cs);
  });
});

describe('J5 이름으로만 찾은 학생 안내', () => {
  it('모든 학생의 지난 학번을 채우라고 한다', () => {
    const t = senCarryText({ senOf: () => '', carried: 3, dropped: 0, droppedTop: 0, any: true, byName: 2 });
    expect(t).toContain("정확히 하려면 모든 학생의 '지난 학번' 열을 채워 다시 올려 주세요(한 명이라도 적으면 '지난 학번'이 빈 학생은 새로 온 학생으로 봅니다).");
  });
});

describe('J6 학기 중 저장 확인창: 확인란을 고르지 않은 센스쿨 계정', () => {
  it('저장하지 않는다고 적는다', () => {
    expect(src('components/AdminMidYear.tsx')).toContain("senWaiting ? '• 센스쿨 계정: 확인란을 고르지 않아 이번에는 저장하지 않습니다.' : '',");
  });
});

describe('J7~J9 글', () => {
  it('설정 폴더 없음: 결과와 누를 사람', () => {
    expect(NO_SETTINGS_FOLDER_TEXT).toBe(
      "앱 설정 폴더가 실행기에 저장되어 있지 않아 학생 명단을 맞추지 않았습니다(아무것도 고치지 않음). Azure 구독 소유자이면서 전역 관리자인 분이 '자동 작업 다시 준비하기'를 눌러 주세요."
    );
    expect(taskErrorText('no settings folder')).toBe(NO_SETTINGS_FOLDER_TEXT);
  });
  it('새 버전 글과 MS 계정 이름', () => {
    const ui = src('components/AdminGraphRunner.tsx');
    expect(ui).toContain('새 버전(v${GRAPH_RUNBOOK_VERSION})이 있습니다.');
    expect(ui).toContain("MS 계정을 못 찾아 'MS 계정' 칸을 비워 둔 학생 ${noAcct}명");
    expect(ui).not.toContain('학교 계정을 못 찾아');
    expect(TASK_META.filter((m) => m.key === 'roster')[0].desc).toContain('(학번·MS 계정도 적음');
  });
});
