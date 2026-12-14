// 검토 12회차 고침(M1~M4) 되풀이 시험. 이름·계정·학번은 모두 지어낸 것이다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { orderedSteps } from './handoverDoc';
import { midSenCheck } from './midYear';
import { checkCourses } from './newYear';
import { IYearStep, YEAR_STEPS } from './yearChecklist';

const step = (id: string): IYearStep => {
  const s = YEAR_STEPS.filter((x) => x.id === id)[0];
  expect(s).toBeDefined();
  return s;
};

describe('M1 학생 명단 맞추기 안내 글', () => {
  it('둘 다로도 알 수 없으면 그대로 맞춘다', () => {
    const t = (step('runnerTasks').cautions || []).join(' ');
    expect(t).toContain('둘 다로도 알 수 없으면 그대로 맞춥니다.');
    expect(t).not.toContain('예전처럼 맞춥니다');
  });
});

describe('M2 MS 계정 앞자리로 막을 때는 따로 알린다', () => {
  it('앞자리 갈래 글', () => {
    const r = midSenCheck(2027, { year: 2027 }, 2026);
    expect(r.block).toBe(
      "학생 통합 자료 '학생' 시트의 MS 계정 앞자리가 아직 2026학년도라 지난 학년도 명단으로 보고 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 학생 계정 학년 전환을 마친 뒤 '🗓️ 새 학년도 한 번에 바꾸기'에서 새 MS 계정이 들어간 새 학년도 학생 명단으로 한 번 바꿔 주세요. 명단을 손으로 바꿨을 때도 같습니다."
    );
  });
  it('확실한 지난 학년도 갈래는 글이 그대로다', () => {
    expect(midSenCheck(2027, { year: 2027, stale: 2026 }).block).toBe(
      "학생 통합 자료 '학생' 시트가 아직 2026학년도 명단이라 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 새 학년도 학생 명단을 먼저 바꿔 주세요('🗓️ 새 학년도 한 번에 바꾸기')."
    );
  });
});

describe('M3 수강이 크게 줄 때 안내', () => {
  const CH = ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'];
  const EH = ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'];
  const co = [CH, ['2', 'A', '1', '국어', '국', '선생가', '', '', '', 'A1', '국어', '국어']];
  const en = (n: number): string[][] => [EH].concat(Array.from({ length: n }, (_, i) => ['2027', '1', '2학년', '1', String(i + 1), `학생${i}`, '', '국어(3)', 'A1']));
  it("'수강' 시트가 이미 새 학년도일 때만 학기 중 다시 올리기를 권한다", () => {
    const w = checkCourses(co, en(5), [], { enroll: en(40) }).issues.filter((i) => /절반이 안 됩니다/.test(i.text))[0];
    expect(w.text).toContain("'수강' 시트가 이미 새 학년도이고 학생 몇 명만 고치려면 '학기 중 다시 올리기'를 씁니다.");
  });
});

describe('M4 새 학년도 순서: 학생 계정 학년 전환이 명단 교체보다 먼저', () => {
  it('체크리스트에서 학생 계정 학년 전환이 학생 명단 바꾸기보다 앞', () => {
    const ids = YEAR_STEPS.map((s) => s.id);
    expect(ids.indexOf('studentMove')).toBeGreaterThanOrEqual(0);
    expect(ids.indexOf('studentMove')).toBeLessThan(ids.indexOf('rosterStudents'));
    // 화면·인수인계 문서 번호 순서도 같다
    const ord = orderedSteps().map((s) => s.id);
    expect(ord.indexOf('studentMove')).toBeLessThan(ord.indexOf('rosterStudents'));
  });
  it('실행기 자동 작업 순서 글이 계정 전환을 명단 교체보다 먼저 적는다', () => {
    const what = step('runnerTasks').what;
    const i = what.indexOf('학생 계정 학년 전환');
    const j = what.indexOf('학생·담임 명단 교체');
    expect(i).toBeGreaterThanOrEqual(0);
    expect(j).toBeGreaterThan(i);
    expect(what).toContain('새 학년도 순서: 학생 계정 학년 전환 → 학생·담임 명단 교체 → 담임 권한 결과 확인 → 졸업생 후보 확인·승인.');
  });
  it('학생 계정 전환·학생 명단 바꾸기 안내가 같은 순서를 말한다', () => {
    expect((step('studentMove').cautions || []).join(' ')).toContain("학생 계정을 먼저 바꾸고, 그다음 '새 학년도 한 번에 바꾸기'로 명단을 바꿉니다.");
    const what = step('rosterStudents').what;
    expect(what).toContain('학생 계정을 먼저 만들거나 바꾼 뒤 올리면 MS 계정 열이 맞습니다.');
    expect(what).toContain('명단을 먼저 바꿨다면 학생 계정 학년 전환 뒤 새 MS 계정이 들어간 학생 명단을 다시 올립니다.');
  });
});
