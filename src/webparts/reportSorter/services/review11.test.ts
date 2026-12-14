// 검토 11회차 고침(L1~L7) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as fs from 'fs';
import * as path from 'path';
import { resultText } from '../components/AdminGraphRunner';
import { midEnrollBlock, midSenCheck, msAccountYear } from './midYear';
import { rosterSwitchedTo, rosterYearOf } from './myClass';
import { checkCourses } from './newYear';
import { YEAR_STEPS } from './yearChecklist';

const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
const sheetOf = (yy: string): string[][] => [
  HEAD,
  ['20201', '2', '2', '1', '가람', `${yy}_20201@x.kr`, '', '', ''],
  ['20202', '2', '2', '2', '나래', `${yy}_20202@x.kr`, '', '', ''],
  ['20203', '2', '2', '3', '다솜', '', '', '', '']
];
const roster27 = { year: 2027, status: 'done', parts: ['학생 명단'], backups: [] };
const enroll27 = { year: 2027, status: 'done', parts: ['수업(수강)'], backups: [] };
const nested = (t: string): boolean => /\([^()]*\(/.test(t);

describe('L6 센스쿨 계정: MS 계정 앞자리가 지난 학년도면 stale이 없어도 막는다', () => {
  it('2월에 수강만 바꾸고 학생 명단은 그대로인 5월(review11c X May27)', () => {
    const hist = [enroll27];
    const ry = rosterYearOf(hist, 2027, new Date(2027, 4, 10), 2027);
    expect(ry).toEqual({ year: 2027 });
    const sw = rosterSwitchedTo(hist, 2027);
    expect(sw).toBe(false);
    const r = midSenCheck(2027, { ...ry, switched: sw }, msAccountYear(sheetOf('26')));
    expect(r.block).toBe(
      "학생 통합 자료 '학생' 시트의 MS 계정 앞자리가 아직 2026학년도라 지난 학년도 명단으로 보고 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 학생 계정 학년 전환을 마친 뒤 '🗓️ 새 학년도 한 번에 바꾸기'에서 새 MS 계정이 들어간 새 학년도 학생 명단으로 한 번 바꿔 주세요. 명단을 손으로 바꿨을 때도 같습니다."
    );
    // 검토 12회차 M2: 확실한 stale로 막을 때는 글이 따로 있다
    expect(midSenCheck(2027, { year: 2027, stale: 2026 }).block).toBe(
      "학생 통합 자료 '학생' 시트가 아직 2026학년도 명단이라 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 새 학년도 학생 명단을 먼저 바꿔 주세요('🗓️ 새 학년도 한 번에 바꾸기')."
    );
    expect(midSenCheck(2027, { year: 2027, stale: 2026 }).block).not.toBe(r.block);
  });
  it('같은 상황 3월(짐작 stale)도 앞자리 26이면 막는다', () => {
    const ry = rosterYearOf([enroll27], 2027, new Date(2027, 2, 10), 2027);
    expect(midSenCheck(2027, ry, 2026).block).toContain('MS 계정 앞자리가 아직 2026학년도');
  });
  it('앱에서 학생 명단을 그 학년도로 바꾼 기록이 있으면 계정 주소가 아직 26이어도 막지 않는다', () => {
    const hist = [enroll27, roster27];
    const ry = rosterYearOf(hist, 2027, new Date(2027, 4, 10), 2027);
    expect(rosterSwitchedTo(hist, 2027)).toBe(true);
    expect(midSenCheck(2027, { ...ry, switched: true }, 2026)).toEqual({});
  });
  it('되돌린 명단 바꾸기 기록은 세지 않는다', () => {
    const back = { year: 2027, status: 'done', parts: ['학생 명단'], backups: [{ kind: 'roster', rolledBackAt: '2027-02-10T00:00:00Z' }] };
    expect(rosterSwitchedTo([back], 2027)).toBe(false);
    expect(rosterSwitchedTo([roster27], 2028)).toBe(false);
  });
  it('앞자리가 올해이거나 알 수 없으면 예전과 같다', () => {
    expect(midSenCheck(2027, { year: 2027 }, 2027)).toEqual({});
    expect(midSenCheck(2027, { year: 2027 })).toEqual({});
    expect(midSenCheck(2027, { year: 2027, stale: 2026, guess: true }).warn).toContain('확인란');
    expect(midSenCheck(2027, { year: 2027, stale: 2026 }, 2027)).toEqual({});
    expect(midSenCheck(2026, { year: 2027 }, 2026).block).toContain('2027학년도를 골랐을 때만');
  });
  it('화면이 바꾼 기록을 넘긴다', () => {
    const root = path.join(__dirname, '../../../..', 'src/webparts/reportSorter/components');
    expect(fs.readFileSync(path.join(root, 'AdminMyClass.tsx'), 'utf8')).toContain('rosterSwitched={rosterSwitchedFor(data, rosterYear)}');
    expect(fs.readFileSync(path.join(root, 'AdminMidYear.tsx'), 'utf8')).toContain('switched: props.rosterSwitched');
  });
});

describe('L3 학생 명단 맞추기 결과 줄에 괄호가 겹치지 않는다', () => {
  const froms = ['msAccount', 'enrollSheet', undefined];
  it('3월 1일 전 기다림 줄', () => {
    expect(resultText('roster', { ok: true, waitNewYear: true, rosterYear: 2027, year: 2026, rosterYearFrom: 'msAccount' } as never)).toBe(
      '✔ 새 학년도 명단이라 3월 1일 전에는 맞추지 않습니다. 학생 시트 2027학년도(MS 계정 앞자리로 봄), 실행기 2026학년도.'
    );
    froms.forEach((f) => {
      const t = resultText('roster', { ok: true, waitNewYear: true, rosterYear: 2027, year: 2026, rosterYearFrom: f } as never);
      expect(nested(t)).toBe(false);
    });
  });
  it('지난 학년도 명단 멈춤 줄', () => {
    froms.forEach((f) => {
      const t = resultText('roster', { ok: true, waitOldRoster: true, rosterYear: 2026, year: 2027, rosterYearFrom: f } as never);
      expect(t.indexOf('학생 시트 2026학년도')).toBeGreaterThan(0);
      expect(nested(t)).toBe(false);
    });
  });
});

describe('L7 수강은 전체 학생 것만 올리게 안내하고, 크게 줄면 알린다', () => {
  it('학기 중 다시 올리기 안내 글', () => {
    expect(midEnrollBlock(2027, { year: 2027 }, [], 2026)).toContain("2027학년도 전체 학생 수강(나이스 학생편성현황 전체)만 올려 먼저 바꿔 주세요.");
    expect(midEnrollBlock(2027, { year: 2027, stale: 2026 }, [], 2026)).toContain('전체 학생 수강(나이스 학생편성현황 전체)');
    [midEnrollBlock(2027, { year: 2027 }, [], 2026), midEnrollBlock(2027, { year: 2027, stale: 2026 }, [2026])].forEach((t) => expect(nested(t || '')).toBe(false));
  });
  const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
  const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
  const co = [CH, ['2', 'A', '1', '국어', '국', '선생가', '', '', '', 'A1', '국어', '국어']];
  const en = (n: number): string[][] => [EH].concat(Array.from({ length: n }, (_, i) => ['2027', '1', '2학년', '1', String(i + 1), `학생${i}`, '', '국어(3)', 'A1']));
  const warn = (up: number, cur: number): string | undefined => {
    const r = checkCourses(co, en(up), [], { enroll: en(cur) });
    const w = r.issues.filter((i) => i.kind === 'enroll' && /절반이 안 됩니다/.test(i.text));
    return w.length ? w[0].text : undefined;
  };
  it('지금 시트의 절반보다 적으면 알림', () => {
    const t = warn(5, 40);
    expect(t).toContain("올린 수강이 5줄로 지금 학생 통합 자료 '수강' 시트 40줄의 절반이 안 됩니다.");
    expect(t).toContain('전체 학생 수강(나이스 학생편성현황 전체)인지 확인해 주세요');
  });
  it('절반 이상이거나 지금 시트가 작거나 지금 시트가 없으면 알리지 않음', () => {
    expect(warn(20, 40)).toBeUndefined();
    expect(warn(30, 40)).toBeUndefined();
    expect(warn(2, 10)).toBeUndefined();
    expect(checkCourses(co, en(3), []).issues.some((i) => /절반이 안 됩니다/.test(i.text))).toBe(false);
    // 오류가 아니라 알림이라 바꾸기는 막지 않는다
    expect(checkCourses(co, en(5), [], { enroll: en(40) }).issues.filter((i) => /절반이 안 됩니다/.test(i.text))[0].level).toBe('warn');
  });
});

describe('L1·L2·L4 글', () => {
  const all = JSON.stringify(YEAR_STEPS);
  it('체크리스트', () => {
    expect(all).toContain('수강 시트 학년도로 명단 학년도를 알아봅니다. 둘 다로도 알 수 없으면 그대로 맞춥니다.');
    expect(all).toContain("안내가 나오면 Azure 구독 소유자이면서 전역 관리자인 분이 '자동 작업 다시 준비하기'를");
    expect(all).not.toContain('구독 소유자이면서 전역 관리자가');
  });
  it('실행기 화면', () => {
    const ui = fs.readFileSync(path.join(__dirname, '../../../..', 'src/webparts/reportSorter/components/AdminGraphRunner.tsx'), 'utf8');
    expect(ui).toContain('앱에서 명단을 바꾼 기록이 없으면 MS 계정 앞자리·수강 시트 학년도로 명단 학년도를 알아봄');
  });
});
