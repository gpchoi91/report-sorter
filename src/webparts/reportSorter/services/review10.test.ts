// 검토 10회차 고침(K1~K6) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { ROSTER_OLD_RUNNER_TEXT, ROSTER_OLD_TEXT, ROSTER_RUNBOOK_VERSION } from './graphRunner';
import { mergeEnrollSheet, midEnrollBlock, uploadEnrollYears } from './midYear';
import { rosterYearOf } from './myClass';
import { senCarryText } from './newYear';
import { enrollSheetYear } from './timetable';
import { YEAR_STEPS } from './yearChecklist';
import { resultText } from '../components/AdminGraphRunner';

const ps = graphRunbookScript();
const fn = (name: string): string => {
  const at = ps.indexOf(`function ${name}(`);
  expect(at).toBeGreaterThan(0);
  const next = ps.indexOf('\nfunction ', at + 10);
  return ps.slice(at, next > 0 ? next : undefined);
};

describe('K1 실행기: 명단 학년도 표시가 없으면 파일로 명단 학년도를 정해 지난 학년도 명단이면 멈춘다', () => {
  const tr = fn('Task-Roster');
  it('표시가 없을 때(0) MS 계정 앞자리, 없으면 수강 시트 학년도', () => {
    expect(tr).toContain('if ($ry -eq 0) {');
    const fb = tr.slice(tr.indexOf('if ($ry -eq 0) {'));
    expect(fb.indexOf('Acct-Year (Roster-Rows $roUsed)')).toBeGreaterThan(0);
    expect(fb.indexOf('Course-Year $rf')).toBeGreaterThan(fb.indexOf('Acct-Year (Roster-Rows $roUsed)'));
    expect(fb).toContain('if ($fy -gt 0) { $ry = $fy }');
  });
  it('판단은 J2 멈춤과 학적변동 반영보다 앞에 있다', () => {
    const at = tr.indexOf('if ($ry -eq 0) {');
    expect(at).toBeGreaterThan(tr.indexOf('$ry = Roster-Year'));
    expect(at).toBeLessThan(tr.indexOf('if ($ry -lt 0) {'));
    expect(at).toBeLessThan(tr.indexOf('if ($ry -gt 0 -and $ry -lt $year) {'));
    expect(at).toBeLessThan(tr.indexOf('$sheet = Enroll-Sheet $ef $year'));
    expect(at).toBeLessThan(tr.indexOf('$latest = Enroll-Latest'));
    expect(at).toBeLessThan(tr.indexOf("'delete row'"));
    expect(at).toBeLessThan(tr.indexOf("'insert row'"));
    // 멈출 때 무엇으로 정했는지 남기고 화면이 보인다
    expect(tr).toContain('rosterYear = $ry; rosterYearFrom = $ryFrom; waitOldRoster = $true');
    // 실행 기록 글에 무엇으로 정했는지 보인다(화면 글을 만드는 함수로 확인)
    expect(resultText('roster', { ok: true, waitOldRoster: true, rosterYear: 2026, year: 2027, rosterYearFrom: 'msAccount' } as never)).toContain('(MS 계정 앞자리로 봄)');
    expect(resultText('roster', { ok: true, waitOldRoster: true, rosterYear: 2026, year: 2027, rosterYearFrom: 'enrollSheet' } as never)).toContain('(수강 시트 학년도로 봄)');
    expect(resultText('roster', { ok: true, waitOldRoster: true, rosterYear: 2026, year: 2027 } as never)).not.toContain('로 봄)');
  });
  it('학생 시트는 한 번만 읽는다', () => {
    expect(tr.split("Wb-Used $rf ([string]$rf.sheet) 'roster'").length - 1).toBe(2);
    expect(tr).toContain("if (-not $roUsed) { $roUsed = Wb-Used $rf ([string]$rf.sheet) 'roster' }");
    expect(tr).toContain('$ro = Roster-Rows $roUsed');
    expect(tr).not.toContain("$ro = Roster-Rows (Wb-Used");
  });
  it('MS 계정 규칙: 채운 칸의 절반 넘게 같은 앞자리(앱 msAccountYear와 같은 모양)', () => {
    const a = fn('Acct-Year');
    expect(a).toContain("'^(\\d{2})_\\d{4,6}@'");
    expect(a).toContain('if ($cnt[$k] * 2 -gt $total) { return (2000 + [int]$k) }');
    expect(a).toContain('if (-not $t) { continue }');
  });
  it('수강 규칙: 학년도 칸에서 가장 많은 학년도, 같으면 이른 학년도(앱 enrollSheetYear와 같음)', () => {
    const c = fn('Course-Year');
    expect(c).toContain('$y -lt 2000 -or $y -gt 2999');
    expect(c).toContain('($cnt[$y] -eq $cnt[$best] -and $y -lt $best)');
    expect(c).toContain('$RW.courseSheet');
    expect(c).toContain('} catch { return 0 }');
    // 수강 시트 이름 낱말이 실행기 낱말 묶음(base64 JSON)에 들어간다
    const words = (ps.match(/[A-Za-z0-9+/]{40,}={0,2}/g) || []).map((x) => Buffer.from(x, 'base64').toString('utf8')).filter((x) => x.indexOf('"enrollWord"') >= 0);
    expect(words.length).toBe(1);
    expect(JSON.parse(words[0])).toEqual(expect.objectContaining({ courseSheet: '수강', courseSkip: ['보관', '인원'] }));
    expect(/[^ -~\r\n\t]/.test(ps)).toBe(false);
  });
  it('버전 17과 체크리스트', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(28);
    expect(ROSTER_RUNBOOK_VERSION).toBe(24);
    expect(ps).toContain('RS_RUNBOOK_VERSION=28');
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).not.toContain('v16');
    // 2회차 인수인계: 낡은 '(v17)' 대신 지금 실행 프로그램 버전(v18), 명단 맞추기 동작은 'v17부터'
    expect(all).not.toContain('(v17)');
    expect(all).toContain(`(v${GRAPH_RUNBOOK_VERSION})`);
    expect(all).toContain('실행 프로그램 v17부터는');
    expect(all).toContain('학생 시트 MS 계정 앞자리');
    expect(all).toContain("3월이 되어도 명단이 아직 지난 학년도이면 켜 두어도 맞추지 않습니다");
  });
});

const H = ['학년도', '학기', '학년', '반', '번호', '성명', '과목', '개설강의실'];
const target = [H, ['2026', '1', '1', '1', '1', '가람', '물리', '1-1'], ['2026', '1', '1', '1', '2', '나래', '물리', '1-1'], ['2026', '1', '2', '1', '1', '다솜', '화학', '2-1']];
const up = [H, ['2027', '1', '2', '1', '1', '가람', '물리', '2-1'], ['2027', '1', '1', '1', '3', '라온', '물리', '1-1'], ['2027', '1', '2', '1', '5', '바다', '화학', '2-1']];

describe('K2 학기 중 수강: 지금 수강 시트가 고른 학년도보다 앞이면 stale이 아니어도 막는다', () => {
  it('2월에 학생 명단만 바꾸고 3월에 새 학년도 수강을 올리면 막고 수강만 올리도록 안내(review10c r2)', () => {
    const hist = [{ year: 2027, status: 'done', parts: ['학생 명단'], backups: [] }];
    const fy = enrollSheetYear(target);
    expect(fy).toBe(2026);
    const ry = rosterYearOf(hist, 2027, new Date(2027, 2, 10), fy);
    expect(ry).toEqual({ year: 2027 });
    const why = midEnrollBlock(2027, ry, uploadEnrollYears(up), fy);
    expect(why).toBe(
      "학생 통합 자료의 '수강' 시트가 아직 2026학년도라 2027학년도 학생 수강을 섞어 넣지 않습니다. '🗓️ 새 학년도 한 번에 바꾸기'에서 2027학년도 전체 학생 수강(나이스 학생편성현황 전체)만 올려 먼저 바꿔 주세요. 올린 시트만 바뀌고 학생 명단은 그대로입니다. 몇 명 것만 올리면 '수강' 시트가 그 학생들로만 바뀝니다."
    );
    // 막지 않으면 섞이던 상황(되풀이 확인용)
    const m = mergeEnrollSheet(target, up, undefined, 2027);
    const years = m.rows.map((r) => r[0]).filter((y, i, a) => a.indexOf(y) === i);
    expect(years.length).toBeGreaterThan(1);
  });
  it('명단도 확실히 지난 학년도면 명단과 수강을 함께 바꾸라고 안내', () => {
    const ry = rosterYearOf([], 2027, new Date(2027, 2, 10), 2026);
    expect(ry).toEqual({ year: 2027, stale: 2026 });
    expect(midEnrollBlock(2027, ry, [2027], 2026)).toContain('2027학년도 명단과 전체 학생 수강(나이스 학생편성현황 전체)으로 먼저 바꿔 주세요');
  });
  it('수강 시트가 고른 학년도이거나 학년도를 모르면 통과', () => {
    expect(midEnrollBlock(2027, { year: 2027 }, [2027], 2027)).toBeUndefined();
    expect(midEnrollBlock(2027, { year: 2027 }, [2027], undefined)).toBeUndefined();
  });
});

describe('K6 원인이 올린 수강 시트의 학년도 칸이면 그 글로 알린다', () => {
  it('확실한 stale + 올린 시트 학년도 칸이 지난 학년도', () => {
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 }, [2026])).toBe(
      "올린 수강 시트의 학년도 칸이 2026학년도이고 학생 통합 자료도 아직 2026학년도라 2027학년도 수강에 넣지 않습니다. '🗓️ 새 학년도 한 번에 바꾸기'에서 2027학년도 명단으로 먼저 바꾼 뒤, 학년도 칸이 2027이거나 빈 수강 시트를 올려 주세요."
    );
  });
  it('지금 시트가 원인이면 시트 글이 먼저', () => {
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 }, [2026], 2026)).toContain("'수강' 시트가 아직 2026학년도라");
  });
  it('stale이 아니면 학년도 칸 고치기 안내(그대로)', () => {
    expect(midEnrollBlock(2027, { year: 2027 }, [2026])).toContain('학년도 칸을 2027로 고치거나 비워서');
  });
});

describe('K3·K4·K5 글', () => {
  it('K3 실제 메뉴 이름', () => {
    expect(ROSTER_OLD_TEXT).toContain("⚙️ 관리 › 새 학년도·학생 자료 › '🗓️ 새 학년도 한 번에 바꾸기'");
  });
  it('K4 누가 누르는지', () => {
    expect(ROSTER_OLD_RUNNER_TEXT).toBe(
      "실행기가 예전 버전이라 옛 학생 파일이나 지난 학년도 명단을 고치거나, 비고에 정식 이름을 적은 학생을 다른 학생으로 보고 줄을 더 넣을 수 있어 막았습니다. Azure 구독 소유자이면서 전역 관리자인 분이 먼저 '자동 작업 다시 준비하기'를 눌러 주세요."
    );
  });
  it("K5 '지난 학번'이 빈 학생", () => {
    const t = senCarryText({ any: true, carried: 2, dropped: 0, byName: 1 } as Parameters<typeof senCarryText>[0]) || '';
    expect(t).toContain("(한 명이라도 적으면 '지난 학번'이 빈 학생은 새로 온 학생으로 봅니다)");
  });
});
