/**
 * 시험 감독 배정표: 2026-12-10 기말고사 표에서 빠진 것(1.63.0)
 *  - 위쪽 표 '4층[홈베이스]'처럼 'n반'이 아닌 장소 칸
 *  - 아래 복도 표 제목이 '복도 및 대기실 감독'(층 칸 '5층[홈베이스]')
 * 실제 엑셀 대신 같은 모양의 가짜 이름 표(ExcelJS처럼 병합 칸은 같은 값이 되풀이됨).
 */
import { IExamDuty, dutyLine, examMessageHtml, parseExamSheets, partnerText } from './examProctor';
import { mergeExamTargets } from './examSend';

const NAMES = ['가선생', '나선생', '다선생', '라선생', '마선생', '바선생', '사선생', '아선생', '자선생', '차선생', '카선생', '타선생', '파선생', '하선생', '강선생', '고선생', '구선생', '남선생', '노선생', '도선생'];
const nums = NAMES.map((n, i) => [String(i + 1), n]);
const N = (i: number): string => NAMES[i - 1];
const E = '';
// A 교시 · B 과목 · C 학년 · D 정/부 · E~N 1~10반 · O 4층[홈베이스]
const head = ['교시', '과목', '학년', E, '1반', '2반', '3반', '4반', '5반', '6반', '7반', '8반', '9반', '10반', '4층[홈베이스]'];
const blank = (): string[] => head.map(() => E);
const at = (cols: { [c: number]: string | undefined }): string[] => {
  const r = blank();
  Object.keys(cols).forEach((c) => (r[Number(c)] = cols[Number(c)] || E));
  return r;
};
const sheet = (hallTitle: string | undefined): string[][] => [
  ['2026.2학기', '2026.2학기', '12월 10일 기말고사 감독배정'],
  [],
  head,
  // 1교시 1학년: 10반 = 정 10, 부 11
  at({ 0: '1', 1: '통합과학', 2: '1학년', 3: '정', 4: '1', 13: '10' }),
  at({ 0: '1', 1: '통합과학', 2: '1학년', 3: '부', 4: '2', 13: '11' }),
  at({}),
  // 4교시: 홈베이스만 = 정 12, 부 13 (부 줄의 5반 칸은 빈칸 '   ')
  at({ 0: '4', 1: '데이터과학', 2: '2학년', 3: '정', 14: '12' }),
  at({ 0: '4', 1: '데이터과학', 2: '2학년', 3: '부', 8: '   ', 14: '13' }),
  at({}),
  // 아래쪽: 고사본부·대기교사(C열) + 오른쪽 복도 표(L~O)
  at({ 2: '고사본부', 4: N(14), ...(hallTitle !== undefined ? { 11: hallTitle, 12: hallTitle, 13: hallTitle, 14: hallTitle } : {}) }),
  at({ 2: '1교시대기교사', 4: N(15), 12: '4층', 13: '5층', 14: '5층[홈베이스]' }),
  at({ 2: '2교시대기교사', 4: N(16), 11: '1교시', 12: N(17), 13: N(18) }),
  at({ 2: '3교시대기교사', 4: N(17), 11: '2교시', 12: N(18), 13: N(19), 14: N(20) }),
  at({ 11: '4교시', 12: N(19) })
];
const school = (rows: string[][]): string[][] => [['2026학년도 2학기 기말고사 12월 10일'], [], ['교시', '과목', '학년', '', '1반', '2반'], ...rows];
const duties = (p: ReturnType<typeof parseExamSheets>, name: string): string[] => (p.people.find((x) => x.name === name) || { duties: [] }).duties.map((d) => d.text);

describe('시험 감독 배정표: 10반·홈베이스(2026-12-10 기말고사 모양)', () => {
  const p = parseExamSheets(sheet('복도 및 대기실  감독 '), nums, { fallbackYear: 2026, todayMonth: 12 });

  it('10반 정·부감독은 10반으로(1반과 섞이지 않음)', () => {
    expect(duties(p, N(10))).toEqual(['1교시 통합과학 1학년 10반 정감독']);
    expect(duties(p, N(11))).toEqual(['1교시 통합과학 1학년 10반 부감독']);
    expect(duties(p, N(1))).toEqual(['1교시 통합과학 1학년 1반 정감독']);
  });

  it("위쪽 표의 '4층[홈베이스]' 칸도 감독 장소로 읽음", () => {
    expect(duties(p, N(12))).toEqual(['4교시 데이터과학 2학년 4층[홈베이스] 정감독']);
    expect(duties(p, N(13))).toEqual(['4교시 데이터과학 2학년 4층[홈베이스] 부감독']);
  });

  it("복도 표 제목이 '복도 및 대기실 감독'이어도 층 × 교시 표로 읽음(5층[홈베이스] 포함)", () => {
    expect(duties(p, N(17))).toEqual(['1교시 복도 및 대기실 감독 4층', '3교시 대기교사']);
    expect(duties(p, N(18))).toEqual(['1교시 복도 및 대기실 감독 5층', '2교시 복도 및 대기실 감독 4층']);
    expect(duties(p, N(19))).toEqual(['2교시 복도 및 대기실 감독 5층', '4교시 복도 및 대기실 감독 4층']);
    expect(duties(p, N(20))).toEqual(['2교시 복도 및 대기실 감독 5층[홈베이스]']);
  });

  it('고사본부·n교시 대기교사는 그대로, 모르는 번호·경고 없음', () => {
    expect(duties(p, N(14))).toEqual(['고사본부']);
    expect(duties(p, N(15))).toEqual(['1교시 대기교사']);
    expect(duties(p, N(16))).toEqual(['2교시 대기교사']);
    expect(p.unknownNumbers).toEqual([]);
    expect(p.warnings).toEqual([]);
    expect(p.date).toBe('2026-12-10');
    expect(p.examName).toBe('기말고사');
  });

  it("복도 표 제목이 없어도 '4층·5층' 칸 줄 + 아래 'n교시'로 표를 알아봄(제목은 '복도감독')", () => {
    const q = parseExamSheets(sheet(undefined), nums, { fallbackYear: 2026, todayMonth: 12 });
    expect(duties(q, N(18))).toEqual(['1교시 복도감독 5층', '2교시 복도감독 4층']);
    expect(duties(q, N(20))).toEqual(['2교시 복도감독 5층[홈베이스]']);
    expect(q.warnings).toEqual([]);
  });

  it("예전 제목 '복도감독'은 예전처럼", () => {
    const q = parseExamSheets(sheet('복도감독'), nums, { fallbackYear: 2026, todayMonth: 12 });
    expect(duties(q, N(17))).toEqual(['1교시 복도감독 4층', '3교시 대기교사']);
  });

  it("어떤 표인지 모르는 'n교시' 이름표 옆 이름은 대기로 읽되 경고", () => {
    const rows = [...sheet('복도감독').slice(0, 9), at({ 2: '고사본부', 4: N(14) }), at({ 2: '1교시', 4: N(15) })];
    const q = parseExamSheets(rows, nums, { fallbackYear: 2026, todayMonth: 12 });
    expect(duties(q, N(15))).toEqual(['1교시 대기']);
    expect(q.warnings.join()).toMatch(/'1교시' 옆 이름/);
  });

  it("위쪽 표의 '비고'·'정/부' 같은 칸은 장소로 보지 않음", () => {
    const h2 = [...head, '비고'];
    const q = parseExamSheets([['12월 10일 기말고사'], h2, ['1', '국어', '1학년', '정', '1', ...Array(10).fill(E), '2']], nums, { fallbackYear: 2026 });
    expect(duties(q, N(1))).toEqual(['1교시 국어 1학년 1반 정감독']);
    expect(duties(q, N(2))).toEqual([]);
  });
});

describe('시험 감독 개인 채팅: 함께 들어가는 선생님(1.63.0)', () => {
  const p = parseExamSheets(sheet('복도 및 대기실 감독'), nums, { fallbackYear: 2026, todayMonth: 12 });
  const duty = (name: string, i = 0): IExamDuty => p.people.find((x) => x.name === name)!.duties[i];

  it('같은 반 정·부감독은 서로를(역할과 함께)', () => {
    expect(duty(N(10)).with).toEqual([{ name: N(11), role: '부감독' }]);
    expect(duty(N(11)).with).toEqual([{ name: N(10), role: '정감독' }]);
    expect(dutyLine(duty(N(12)))).toBe(`4교시 데이터과학 2학년 4층[홈베이스] 정감독 · 함께: ${N(13)} 선생님(부감독)`);
  });

  it('다른 반·다른 교시 사람은 함께로 넣지 않음, 혼자인 복도 칸은 함께 없음', () => {
    expect(duty(N(1)).with).toEqual([{ name: N(2), role: '부감독' }]);
    expect(duty(N(20)).with).toBeUndefined();
    expect(dutyLine(duty(N(20)))).toBe('2교시 복도 및 대기실 감독 5층[홈베이스]');
  });

  it('고사본부·같은 교시 대기교사는 같은 칸 사람끼리', () => {
    const rows = [...sheet('복도감독').slice(0, 9), at({ 2: '고사본부', 4: N(14), 5: N(15), 6: N(16) }), at({ 2: '1교시대기교사', 4: N(17), 5: N(18) }), at({ 2: '2교시대기교사', 4: N(19) })];
    const q = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    const d = (n: string): string => dutyLine(q.people.find((x) => x.name === n)!.duties[0]);
    expect(d(N(14))).toBe(`고사본부 · 함께: ${N(15)}, ${N(16)} 선생님`);
    expect(d(N(17))).toBe(`1교시 대기교사 · 함께: ${N(18)} 선생님`);
    expect(d(N(19))).toBe('2교시 대기교사');
  });

  it('사람이 많으면 6분까지만 + 외 n분', () => {
    const d: IExamDuty = { period: 0, text: '운영진', with: NAMES.slice(0, 8).map((name) => ({ name })) };
    expect(dutyLine(d)).toBe(`운영진 · 함께: ${NAMES.slice(0, 6).join(', ')} 선생님 외 2분`);
  });

  it('넘버 시트에 같은 이름이 두 번호여도 자기 자신은 함께로 넣지 않음', () => {
    const q = parseExamSheets([['12월 10일 기말고사'], head, ['1', '국어', '1학년', '정', '1'], ['1', '국어', '1학년', '부', '3']], [['1', '김철수'], ['3', '김철수']], { fallbackYear: 2026 });
    expect(q.people[0].duties.every((x) => !x.with)).toBe(true);
  });

  it('개인 채팅 본문에 함께 안내가 들어감(이름은 HTML 이스케이프)', () => {
    const html = examMessageHtml({ appName: '편의 기능', name: N(10), date: '2026-12-10', examName: '기말고사', duties: [{ period: 1, text: '1교시 국어 1반 정감독', with: [{ name: '<b>x', role: '부감독' }] }] });
    expect(html).toContain('· 1교시 국어 1반 정감독<br>&nbsp;&nbsp;&nbsp;함께: &lt;b&gt;x 선생님(부감독)');
  });
});

describe('1회차 검토 반영(1.63.0)', () => {
  const T = (rows: string[][]): ReturnType<typeof parseExamSheets> => parseExamSheets([['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반', '2반', ...rows[0]], ...rows.slice(1)], nums, { fallbackYear: 2026 });

  it("위쪽 표의 '인원' 같은 숫자 열은 감독으로 읽지 않고 경고", () => {
    const p = T([['인원'], ['1', '국어', '1학년', '정', '1', '2', '3']]);
    expect(duties(p, N(3))).toEqual([]);
    expect(p.warnings.join()).toMatch(/'인원' 칸은 감독 장소가 아니라고 보고 건너뛰었습니다/);
  });

  it("'도서관'·'시청각실' 칸은 장소로 읽음", () => {
    const p = T([['도서관', '시청각실'], ['1', '국어', '1학년', '정', '', '', '3', '4']]);
    expect(duties(p, N(3))).toEqual(['1교시 국어 1학년 도서관 정감독']);
    expect(duties(p, N(4))).toEqual(['1교시 국어 1학년 시청각실 정감독']);
  });

  it('번호가 아닌 감독 칸은 건너뛰되 경고, 넘버 시트에 있는 이름이면 그대로 읽음', () => {
    const p = T([[], ['1', '국어', '1학년', '정', '3,4', N(5)]]);
    expect(p.warnings.join()).toMatch(/읽지 못한 감독 칸이 1개 있습니다\(1교시 1학년 1반 정감독 '3,4'\)/);
    expect(duties(p, N(5))).toEqual(['1교시 국어 1학년 2반 정감독']);
  });

  it('병합하지 않은 빈 부감독 줄은 위 줄의 교시·과목·학년을 써서 정감독과 짝', () => {
    const p = T([[], ['2', '국어', '1학년', '정', '1', ''], ['', '', '', '부', '2', '']]);
    expect(duties(p, N(2))).toEqual(['2교시 국어 1학년 1반 부감독']);
    expect(p.people.find((x) => x.name === N(2))!.duties[0].with).toEqual([{ name: N(1), role: '정감독' }]);
    expect(p.warnings).toEqual([]);
  });

  it('감독과 같은 교시 대기교사가 함께 적히면 둘 다 안내 + 경고, 복도 제목에 대기가 있어도 감독 겹침은 경고', () => {
    const base = sheet('복도 및 대기실 감독');
    // 17번: 1교시 복도 4층 + 1교시 1반 정감독(겹침)
    base[3] = at({ 0: '1', 1: '통합과학', 2: '1학년', 3: '정', 4: '17', 13: '10' });
    const p = parseExamSheets(base, nums, { fallbackYear: 2026 });
    expect(p.warnings.join()).toContain(`${N(17)} 선생님 1교시 감독이 두 곳 이상에 겹칩니다`);
    // 17번은 3교시 대기교사뿐이라 대기 겹침 경고는 없음, 15번(1교시 대기교사)을 1교시 감독으로도 넣으면 경고
    base[4] = at({ 0: '1', 1: '통합과학', 2: '1학년', 3: '부', 4: '15', 13: '11' });
    const q = parseExamSheets(base, nums, { fallbackYear: 2026 });
    expect(q.warnings.join()).toContain(`${N(15)} 선생님 1교시에 감독과 대기가 함께 적혀 있어 둘 다 안내합니다`);
    expect(duties(q, N(15))).toEqual(['1교시 통합과학 1학년 1반 부감독', '1교시 대기교사']);
  });

  it("'※ 복도 순찰 유의' 같은 안내 글은 복도 표 제목으로 보지 않음(고사본부·대기 그대로)", () => {
    const rows = sheet('복도 및 대기실 감독');
    rows.splice(9, 0, at({ 0: '※ 복도 순찰 유의' }));
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(14))).toEqual(['고사본부']);
    expect(duties(p, N(18))).toEqual(['1교시 복도 및 대기실 감독 5층', '2교시 복도 및 대기실 감독 4층']);
  });

  it('복도 표가 왼쪽이고 고사본부가 오른쪽이어도 둘 다 읽음, 병합된 층 아래 두 분은 서로 함께', () => {
    const rows = [
      ['12월 10일 기말고사'],
      ['교시', '과목', '학년', '', '1반'],
      ['1', '국어', '1학년', '정', '1'],
      [],
      ['복도감독', '복도감독', '복도감독', '', '', '고사본부', N(14)],
      ['', '4층', '4층', '', '', '1교시대기교사', N(15)],
      ['1교시(08:40~)', '17', '18']
    ];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(14))).toEqual(['고사본부']);
    expect(duties(p, N(15))).toEqual(['1교시 대기교사']);
    expect(dutyLine(p.people.find((x) => x.name === N(17))!.duties[0])).toBe(`1교시 복도감독 4층 · 함께: ${N(18)} 선생님`);
  });
});

describe('시험 감독 보내기: 같은 계정 두 이름이면 함께에서 자기 다른 이름은 뺌', () => {
  it('mergeExamTargets', () => {
    const r = mergeExamTargets([
      { p: { name: '김영수', duties: [{ period: 1, text: '1교시 1반 정감독', with: [{ name: '김영수(국어)', role: '부감독' }] }] }, t: { email: 'k@x' }, shared: { sent: 2, missing: 0 } },
      { p: { name: '김영수(국어)', duties: [{ period: 2, text: '2교시 2반 부감독', with: [{ name: '박영희', role: '정감독' }] }] }, t: { email: 'k@x' } }
    ]);
    expect(r).toHaveLength(1);
    expect(r[0].p.duties.map(partnerText)).toEqual(['', '함께: 박영희 선생님(정감독)']);
  });
});

describe('2회차 검토 반영(1.63.0)', () => {
  const T = (extra: string[], rows: string[][]): ReturnType<typeof parseExamSheets> => parseExamSheets([['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반', '2반', ...extra], ...rows], nums, { fallbackYear: 2026 });

  it("'시험실 수'·'실시여부' 칸은 장소가 아님, '시청각실'·'본관'·'강당'은 장소", () => {
    const p = T(['시험실 수', '실시여부', '본관', '강당'], [['1', '국어', '1학년', '정', '', '', '3', 'O', '4', '5']]);
    expect(duties(p, N(3))).toEqual([]);
    expect(duties(p, N(4))).toEqual(['1교시 국어 1학년 본관 정감독']);
    expect(duties(p, N(5))).toEqual(['1교시 국어 1학년 강당 정감독']);
    expect(p.warnings.join()).not.toMatch(/'O'/);
  });

  it("'-'·'X'·'휴' 칸은 조용히 건너뛰고, 다른 글자 칸은 경고 하나로 묶음", () => {
    const p = T([], [['1', '국어', '1학년', '정', '-', 'X'], ['1', '국어', '1학년', '부', '휴', '?'], ['2', '국어', '1학년', '정', '??', '1']]);
    expect(p.warnings).toEqual(["번호가 아니라 읽지 못한 감독 칸이 2개 있습니다(1교시 1학년 2반 부감독 '?', 2교시 1학년 1반 정감독 '??'). 감독 번호로 고쳐 다시 올려 주세요."]);
  });

  it('교시 칸에 시각만 있으면 그 줄은 안내하지 않고 경고(8교시로 읽지 않음), 부 줄로도 번지지 않음', () => {
    const p = T([], [['08:40~09:30', '국어', '1학년', '정', '1', ''], ['', '', '', '부', '2', '']]);
    expect(p.people).toHaveLength(0);
    expect(p.warnings.join()).toMatch(/교시\('08:40~09:30'\)를 읽지 못해 안내하지 않습니다/);
  });

  it('부 줄에 교시만 적고 과목·학년을 비워도 위 줄 값을 써서 정·부가 짝', () => {
    const p = T([], [['1교시', '국어', '1학년', '정', '1', ''], ['1교시', '', '', '부', '2', ''], ['2', '수학', '2학년', '정', '3', '']]);
    expect(duties(p, N(2))).toEqual(['1교시 국어 1학년 1반 부감독']);
    expect(p.people.find((x) => x.name === N(2))!.duties[0].with).toEqual([{ name: N(1), role: '정감독' }]);
    expect(duties(p, N(3))).toEqual(['2교시 수학 2학년 1반 정감독']);
  });

  it('복도 표 아래 빈 줄 뒤 다른 표는 복도로 읽지 않음, 제목이 층 위에만 있어도 왼쪽 교시 칸을 찾음', () => {
    const rows = [
      ['12월 10일 기말고사'],
      ['교시', '과목', '학년', '', '1반'],
      ['1', '국어', '1학년', '정', '1'],
      [],
      ['', '', '', '', '', '복도감독', '복도감독'],
      ['', '', '', '', '', '4층', '5층'],
      ['', '', '', '', '1교시', '17', '18'],
      [],
      ['', '', '', '', '1교시', '19']
    ];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(17))).toEqual(['1교시 복도감독 4층']);
    expect(duties(p, N(18))).toEqual(['1교시 복도감독 5층']);
    expect(duties(p, N(19))).toEqual(['1교시 대기']);
  });

  it('넘버 시트 같은 이름 두 번호를 둘 다 쓰면 경고', () => {
    const p = parseExamSheets(school([['1', '국어', '1', '정', '1', ''], ['2', '국어', '1', '정', '3', '']]), [['1', '김철수'], ['3', '김철수']], { fallbackYear: 2026 });
    expect(p.warnings.join()).toMatch(/넘버 시트에 '김철수' 선생님이 1번·3번 두 번호로 적혀 있어/);
  });

  it('읽은 줄 수(시험실·복도·대기·본부)', () => {
    const p = parseExamSheets(sheet('복도 및 대기실 감독'), nums, { fallbackYear: 2026 });
    expect(p.counts).toEqual({ room: 6, hall: 6, wait: 3, day: 1 });
  });
});

describe('3회차 검토 반영(1.63.0)', () => {
  it("복도 표 왼쪽 'n교시 + 이름' 이름표(대기)는 그대로 읽음(교시 칸은 층에 가장 가까운 한 칸)", () => {
    const rows = [
      ['12월 10일 기말고사'],
      ['교시', '과목', '학년', '', '1반'],
      ['1', '국어', '1학년', '정', '1'],
      [],
      ['고사본부', N(14), '', '', '복도감독', '복도감독'],
      ['', '', '', '', '', '4층'],
      ['1교시', N(15), '', '', '1교시', '17'],
      ['2교시', N(16), '', '', '2교시', '18']
    ];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(14))).toEqual(['고사본부']);
    expect(duties(p, N(15))).toEqual(['1교시 대기']);
    expect(duties(p, N(16))).toEqual(['2교시 대기']);
    expect(duties(p, N(17))).toEqual(['1교시 복도감독 4층']);
    expect(duties(p, N(18))).toEqual(['2교시 복도감독 4층']);
  });

  it('복도 표 중간 빈 줄 하나는 넘어가고, 교시 칸이 빈 둘째 줄은 위 교시', () => {
    const rows = [
      ['12월 10일 기말고사'],
      ['교시', '과목', '학년', '', '1반'],
      ['1', '국어', '1학년', '정', '1'],
      [],
      ['복도감독', '복도감독'],
      ['', '4층'],
      ['1교시', '17'],
      ['', '18'],
      [],
      ['제3교시', '19']
    ];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(18))).toEqual(['1교시 복도감독 4층']);
    expect(dutyLine(p.people.find((x) => x.name === N(17))!.duties[0])).toBe(`1교시 복도감독 4층 · 함께: ${N(18)} 선생님`);
    expect(duties(p, N(19))).toEqual(['3교시 복도감독 4층']);
  });

  it('학년 칸이 없는 표: 같은 교시 다른 과목 줄은 서로 함께가 아님', () => {
    const rows = [['12월 10일 기말고사'], ['교시', '과목', '', '1반'], ['1', '국어', '정', '1'], ['1', '국어', '부', '2'], ['1', '영어', '정', '3'], ['1', '영어', '부', '4']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(p.people.find((x) => x.name === N(1))!.duties[0].with).toEqual([{ name: N(2), role: '부감독' }]);
    expect(p.people.find((x) => x.name === N(3))!.duties[0].with).toEqual([{ name: N(4), role: '부감독' }]);
  });

  it('과목 이어 쓰기는 같은 학년일 때만', () => {
    const rows = [['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반'], ['1', '국어', '1학년', '정', '1'], ['1', '', '2학년', '정', '2']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(2))).toEqual(['1교시 2학년 1반 정감독']);
  });

  it("정/부 칸이 '정감독'·'부감독'이어도 읽음, 시험실을 하나도 못 찾으면 경고", () => {
    const p = parseExamSheets([['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반'], ['1', '국어', '1학년', '정감독', '1'], ['1', '국어', '1학년', '부감독', '2']], nums, { fallbackYear: 2026 });
    expect(duties(p, N(1))).toEqual(['1교시 국어 1학년 1반 정감독']);
    expect(duties(p, N(2))).toEqual(['1교시 국어 1학년 1반 부감독']);
    const q = parseExamSheets([['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반'], ['1', '국어', '1학년', '', '1'], [], ['고사본부', N(14)]], nums, { fallbackYear: 2026 });
    expect(q.warnings.join()).toMatch(/시험실 감독을 하나도 찾지 못했습니다/);
  });

  it('한 시험실에 정감독이 두 분이면 함께를 넣지 않고 경고', () => {
    const rows = [['12월 10일 기말고사'], ['교시', '과목', '학년', '', '1반'], ['1', '국어', '1학년', '정', '1'], ['1', '영어', '1학년', '정', '2']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(p.people.every((x) => x.duties.every((d) => !d.with))).toBe(true);
    expect(p.warnings.join()).toMatch(/1교시 한 시험실에 같은 역할/);
  });

  it("모의고사: '1교시(08:40~10:00)' 교시 칸도 읽고 '응시인원' 칸은 장소가 아님", () => {
    const rows = [['6월 4일 학력평가'], ['', '', '1학년', '1학년', '1학년', '1학년'], ['영역', '교시', '1반', '2반', '3반', '응시인원'], ['국어', '1교시(08:40~10:00)', '1', '2', '', '20']];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(1))).toEqual(['1교시 국어 1학년 1반 감독']);
    expect(p.people.find((x) => x.name === N(20))).toBeUndefined();
  });
});

describe('4회차 검토 반영(1.63.0)', () => {
  it("복도 표 바로 밑 '예비 | 이름'·'방송실 | 이름' 줄은 복도 둘째 줄로 읽지 않음", () => {
    const rows = [
      ['12월 10일 기말고사'],
      ['교시', '과목', '학년', '', '1반'],
      ['1', '국어', '1학년', '정', '1'],
      [],
      ['복도감독', '복도감독'],
      ['', '4층'],
      ['1교시', '17'],
      ['방송실', N(20)]
    ];
    const p = parseExamSheets(rows, nums, { fallbackYear: 2026 });
    expect(duties(p, N(20))).toEqual(['방송실 대기']);
  });

  it("모의고사 '특수' 같은 장소 이름은 빠지지 않음, 시험실 0건이면 경고", () => {
    const rows = [['6월 4일 학력평가'], ['', '', '1학년', '1학년', '1학년', '1학년'], ['영역', '교시', '1반', '2반', '3반', '특수'], ['국어', '1교시', '', '', '', '5']];
    expect(duties(parseExamSheets(rows, nums, { fallbackYear: 2026 }), N(5))).toEqual(['1교시 국어 1학년 특수 감독']);
    const q = parseExamSheets([['6월 4일 학력평가'], ['영역', '교시', '1반', '2반', '3반'], ['국어', '1교시 국어', '1', '2', '3']], nums, { fallbackYear: 2026 });
    expect(q.warnings.join()).toMatch(/시험실 감독을 하나도 찾지 못했습니다/);
  });
});
