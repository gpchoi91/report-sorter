/**
 * 10회차 g1 시험: 정식 이름(학생 시트 비고 '정식 이름: …') 남은 빈틈.
 * R10C-1(분류: 영문·숫자 나누기, 이어 쓴 낱말, 붙인 짧은 이름은 확인), R10C-2·R10F-2(다시 올리기·새 학년도: 동아리·부르는 이름),
 * R10U-1(미리 보기 학번), R10C-5·R10F-3(정식 이름 지우기·'정식 이름(여권):' 알림), R10F-6(학적변동 계정 할 일·두 이름 기록·실행기),
 * R10U-9('이름 다름' 해결법), R10U-4·R10U-5(체크리스트 글). 모두 동작 시험이고 이름은 모두 지어낸 가짜 이름이다.
 */
import { FORMAL_NAME_FIX, FORMAL_NAME_HOWTO, dropBlankFormal, formalNameFromNote, formalNoteIssue, hasFormalLabel } from './studentName';
import { IStudent, classifyPath } from './classify';
import { studentSheetWarnings } from './roster';
import {
  clubsInStudentSheet,
  formalCarryText,
  keptClub,
  planSenCarry,
  putClubsInRecords,
  readStudents,
  replacedClubs,
  rowsForSheet,
  studentRecords
} from './newYear';
import { IEaInput, IEaRow, enrollTodo, rosterCheck } from './enrollAccounts';
import { ICUser } from './m365Center';
import { IClassStudent, accountNameFits, applyEnrollment } from './myClass';
import { graphRunbookScript } from './graphRunbook';
import { FORMAL_NAME_RULES, YEAR_STEPS } from './yearChecklist';

const st = (grade: number, cls: number, num: number, name: string, formalName?: string): IStudent => ({ grade, cls, num, name, ...(formalName ? { formalName } : {}) });

describe('R10C-1 보고서 분류: 숫자가 붙거나 낱말을 다르게 이어 쓴 정식 이름', () => {
  const roster = [
    st(1, 1, 1, '가상일', 'MAPLE TESTNAME'),
    st(1, 1, 2, '나가상', 'ZOE QUILL BRAMBLE'),
    st(1, 2, 3, '다가상', 'MA KE'),
    st(1, 2, 4, '라가상', 'AN NA'),
    st(1, 2, 5, '마가상', 'NGUYEN VAN TESTA')
  ];
  const res = (p: string): { reason: string; name?: string } => {
    const r = classifyPath(p, roster);
    return { reason: r.reason, name: r.student && (r.student as IStudent).name };
  };
  it('이름 뒤에 숫자를 붙여도 그 학생(영문과 숫자 사이도 낱말 경계)', () => {
    expect(res('MAPLE TESTNAME1.hwp')).toEqual({ reason: 'name', name: '가상일' });
    expect(res('MAPLETESTNAME2.hwp')).toEqual({ reason: 'name', name: '가상일' });
    expect(res('MAPLE TESTNAME2차 보고서.hwp')).toEqual({ reason: 'name', name: '가상일' });
  });
  it('세 낱말 이상 정식 이름의 일부만 붙여 써도 그 학생', () => {
    expect(res('ZoeQuill Bramble.hwp')).toEqual({ reason: 'name', name: '나가상' });
    expect(res('Zoe QuillBramble 감상문.hwp')).toEqual({ reason: 'name', name: '나가상' });
    expect(res('NguyenVan Testa.hwp')).toEqual({ reason: 'name', name: '마가상' });
    // 낱말 경계가 정식 이름 낱말 경계와 맞지 않으면 맞지 않음
    expect(res('Zoequ Illbramble.hwp').reason).toBe('none');
  });
  it('붙여 쓴 짧은 정식 이름이 흔한 낱말과 같으면 확인을 묻는다(name-weak)', () => {
    expect(res('How to make paper 보고서.hwp')).toEqual({ reason: 'name-weak', name: '다가상' });
    expect(res('Anna Karenina 감상문.hwp')).toEqual({ reason: 'name-weak', name: '라가상' });
    // 띄어 쓴 정식 이름 그대로면 확인 없이
    expect(res('MA KE 보고서.hwp')).toEqual({ reason: 'name', name: '다가상' });
    // 7글자 이상 붙인 이름은 확인 없이
    expect(res('MapleTestname 보고서.hwp')).toEqual({ reason: 'name', name: '가상일' });
  });
});

describe('R10C-2·R10F-2·R10U-1 다시 올리기·새 학년도: 정식 이름으로 올린 학생', () => {
  const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
  const CUR = [
    HEAD,
    ['10101', '1', '1', '1', '가상일', '26_10101@test.example', 'sen0101', '과학반', '정식 이름: MAPLE TESTNAME'],
    ['10102', '1', '1', '2', '나가상', '26_10102@test.example', '', '미술반', '']
  ];
  const at = (rows: string[][], i: number, col: string): string => rows[i][HEAD.indexOf(col)];
  it('같은 학년도: 동아리·센스쿨 계정·정식 이름을 이어받고 학생 시트 이름(부르는 이름)을 그대로 둔다', () => {
    const up = [
      ['학번', '학년', '반', '번호', '이름'],
      ['10101', '1', '1', '1', 'MAPLE TESTNAME'],
      ['10102', '1', '1', '2', '나가상']
    ];
    const list = readStudents(up).list;
    const keep = clubsInStudentSheet(CUR);
    expect(keptClub(keep, '10101', 'Maple Testname')).toBe('과학반');
    const c = planSenCarry(CUR, list, true);
    const records = studentRecords(list, keep, c.senOf, c.formalOf, c.nameOf);
    const rows = rowsForSheet(HEAD, records).rows;
    expect(at(rows, 0, '이름')).toBe('가상일');
    expect(at(rows, 0, '동아리')).toBe('과학반');
    expect(at(rows, 0, '센스쿨 계정')).toBe('sen0101');
    expect(at(rows, 0, '비고')).toBe('정식 이름: MAPLE TESTNAME');
    expect(at(rows, 1, '동아리')).toBe('미술반');
    // 앱 동아리를 바꾸는 학생으로 세지 않음(그대로 남으니까)
    expect(replacedClubs(records, keep)).toEqual([]);
    const t = formalCarryText(c) || '';
    expect(t).toContain('정식 이름이 없는 학생 1명(학번 10101)은');
    expect(t).toContain('올린 이름이 지금 비고의 정식 이름과 같은 학생 1명(학번 10101)은 학생 시트 이름(부르는 이름)을 그대로 둡니다');
    expect(t).not.toMatch(/가상일|MAPLE/);
  });
  it('영문 대소문자만 달라도 동아리를 남기고, 학생 동아리 편성의 정식 이름 줄도 그 학생 칸에 넣는다', () => {
    const list = readStudents([['학번', '이름'], ['10101', 'Maple Testname']]).list;
    const c = planSenCarry(CUR, list, true);
    const records = studentRecords(list, clubsInStudentSheet(CUR), c.senOf, c.formalOf, c.nameOf);
    expect(records[0].known.name).toBe('가상일');
    expect(records[0].known.club).toBe('과학반');
    const put = putClubsInRecords(records, [['10101', 'MAPLE TESTNAME', '천문반']]);
    expect(put).toEqual({ put: 1, missing: [] });
    expect(records[0].known.club).toBe('천문반');
  });
  it('올린 비고가 정식 이름을 지우면 올린 이름을 쓰고 비고에서 그 토막을 지운다(R10C-5·R10F-3)', () => {
    const up = [
      ['학번', '이름', '비고'],
      ['10101', '가상일', '정식 이름: 없음'],
      ['10102', '나가상', '상담 있음']
    ];
    const list = readStudents(up).list;
    const c = planSenCarry(CUR, list, true);
    const rows = rowsForSheet(HEAD, studentRecords(list, undefined, c.senOf, c.formalOf, c.nameOf)).rows;
    expect(at(rows, 0, '비고')).toBe('');
    expect(at(rows, 1, '비고')).toBe('상담 있음');
    expect(c.formalCarried).toBe(0);
    const t = formalCarryText(c) || '';
    expect(t).toContain("'정식 이름: 없음'처럼 적은 학생 1명(학번 10101)은 정식 이름을 지웁니다");
    expect(t).not.toContain('이어받습니다');
    // 다음에 읽을 때 노란 알림이 남지 않는다
    expect(formalNoteIssue(at(rows, 0, '비고'))).toBeUndefined();
  });
  it('새 학년도: 이어받지 못한 학생은 지난 학번, 이름으로만 찾은 학생은 새 학번을 보인다(10명 넘으면 외 N명)', () => {
    const cur = [HEAD, ['10101', '1', '1', '1', '가상일', '', '', '', '정식 이름: MAPLE TESTNAME']];
    for (let n = 2; n <= 13; n++) cur.push([`101${n < 10 ? '0' : ''}${n}`, '1', '1', String(n), `가상학생${n}`, '', '', '', `정식 이름: TESTNAME NO${n}`]);
    const list = readStudents([['학번', '학년', '반', '번호', '이름'], ['20105', '2', '1', '5', 'MAPLE TESTNAME']]).list;
    const c = planSenCarry(cur, list, false);
    const t = formalCarryText(c) || '';
    expect(t).toContain('그 가운데 1명(새 학번 20105)은 이름과 지난 학년으로만 찾았으니');
    expect(t).toContain('12명(지난 학번 10102, 10103');
    expect(t).toContain('외 2명)은 새 명단에서 같은 학생을 확실히 찾지 못해');
    const rec = studentRecords(list, undefined, c.senOf, c.formalOf, c.nameOf);
    expect(rec[0].known.name).toBe('가상일');
  });
  it('올린 이름이 학생 시트 이름이면 이름은 그대로(바뀜 알림 없음)', () => {
    const list = readStudents([['학번', '이름'], ['10101', '가상일']]).list;
    const c = planSenCarry(CUR, list, true);
    expect(c.nameOf!(list[0])).toBe('');
    expect(formalCarryText(c)).not.toContain('그대로 둡니다');
  });
});

describe("R10C-5 '정식 이름(여권):' 같은 꼴과 지우는 값", () => {
  it('머리말 찾기·지우기', () => {
    expect(hasFormalLabel('정식 이름: 없음')).toBe(true);
    expect(hasFormalLabel('정식이름(여권): MAPLE')).toBe(true);
    expect(hasFormalLabel('체육 면제')).toBe(false);
    expect(dropBlankFormal('전학 예정, 정식 이름: 없음')).toBe('전학 예정');
    expect(dropBlankFormal('정식 이름: -, 체육 면제')).toBe('체육 면제');
    expect(dropBlankFormal('정식 이름: MAPLE TESTNAME')).toBe('정식 이름: MAPLE TESTNAME');
    expect(dropBlankFormal('체육 면제')).toBe('체육 면제');
  });
  it("'정식 이름(여권): …'은 읽지 않고 노란 막대에 학번만 알린다", () => {
    expect(formalNameFromNote('정식 이름(여권): MAPLE TESTNAME')).toBeUndefined();
    expect(formalNoteIssue('정식 이름(여권): MAPLE TESTNAME')).toBe('label');
    expect(formalNoteIssue('정식 이름: MAPLE TESTNAME (여권)')).toBeUndefined();
    const w = studentSheetWarnings([
      ['학번', '학년', '반', '번호', '이름', '비고'],
      ['20101', 2, 1, 1, '가상학생', '정식 이름(여권): MAPLE TESTNAME']
    ] as (string | number)[][]);
    expect(w.join(' ')).toContain("콜론 사이에 다른 글이 있어 읽지 않은 학생이 1명 있습니다(학번 20101)");
    expect(w.join(' ')).not.toContain('가상학생');
  });
  it('안내 글: 지우는 법·이름 칸에는 부르는 이름', () => {
    expect(FORMAL_NAME_HOWTO).toContain("올리는 파일 비고에 '정식 이름: 없음'이라고 적습니다");
    expect(FORMAL_NAME_HOWTO).toContain('이름 칸에는 학생 시트 이름(부르는 이름)을 적습니다');
  });
});

describe('R10F-6 학적변동 계정 할 일·우리 반·실행기: 정식 이름으로 적힌 학적변동', () => {
  const NOW = Date.parse('2026-06-10T03:00:00Z');
  const u = (id: string, upn: string, name: string, x: Partial<ICUser> = {}): ICUser => ({ id, userPrincipalName: upn, displayName: name, accountEnabled: true, ...x });
  const users = [u('a', '26_20101@school.kr', '20101 가상학생', { assignedLicenses: [{ skuId: 'STU' }] })];
  const row = (kind: string, name: string, x: Partial<IEaRow> = {}): IEaRow => ({ kind, id: '20101', name, inDate: '', outDate: '', ...x });
  const base = (x: Partial<IEaInput>): IEaInput => ({ rows: [], users, groups: [], runs: [], prefix: '26', domain: 'school.kr', nameFormat: 'idName', now: NOW, ...x });
  const roster = [st(2, 1, 1, '가상학생', 'MAPLE TESTNAME')];
  it('전출 성명이 정식 이름이어도 명단을 주면 그 계정을 막는다(주지 않으면 확인과 비고 안내)', () => {
    const rows = [row('전출', 'MAPLE TESTNAME', { outDate: '2026-06-01' })];
    const withRoster = enrollTodo(base({ rows, roster }));
    expect(withRoster.map((x) => x.action)).toEqual(['block']);
    expect(withRoster[0].user!.id).toBe('a');
    const without = enrollTodo(base({ rows }));
    expect(without[0].action).toBe('check');
    expect(without[0].problem).toContain("비고에 '정식 이름: …'으로 다른 이름을 적어 두면 같은 학생으로 봅니다");
  });
  it('시트 이름(전출)·정식 이름(재입학) 두 줄은 한 학생: 늦은 재입학만 본다', () => {
    const rows = [row('전출', '가상학생', { outDate: '2026-03-10', row: 2 }), row('재입학', 'MAPLE TESTNAME', { inDate: '2026-05-01', row: 3 })];
    // 계정이 살아 있으니 할 일 없음(예전에는 전출 줄이 따로 남아 '로그인 막기'가 떴음)
    expect(enrollTodo(base({ rows, roster })).filter((x) => x.action === 'block')).toEqual([]);
    expect(enrollTodo(base({ rows })).some((x) => x.action === 'block')).toBe(true);
  });
  it('명단과 계정 맞춰 보기: 학적변동에 정식 이름으로 나온 학생은 다시 제안하지 않는다', () => {
    const none: ICUser[] = [];
    const r = rosterCheck(roster, base({ users: none }), {}, ['20101|mapletestname']);
    expect(r.missing).toEqual([]);
    expect(rosterCheck(roster, base({ users: none }), {}, []).missing.length).toBe(1);
  });
  it('우리 반: 두 이름 기록은 한 학생(늦은 기록)으로 본다', () => {
    const list: IClassStudent[] = [{ id: '20101', grade: 2, cls: 1, num: 1, name: '가상학생', formalName: 'MAPLE TESTNAME' }];
    const out = applyEnrollment(
      list,
      [
        { kind: '전출', id: '20101', name: '가상학생', outDate: '2026-03-10', inDate: '' },
        { kind: '재입학', id: '20101', name: 'MAPLE TESTNAME', inDate: '2026-05-01', outDate: '' }
      ],
      2,
      1,
      '2026-06-10'
    );
    expect(out.length).toBe(1);
    expect(out[0].left).toBeUndefined();
    expect(out[0].joined).toBeDefined();
  });
  it('계정 찾기 이름 비교(앱 Graph 찾기가 쓰는 함수)', () => {
    expect(accountNameFits('20101 MAPLE TESTNAME', '가상학생', 'Maple Testname')).toBe(true);
    expect(accountNameFits('20101 OTHER', '가상학생', 'MAPLE TESTNAME')).toBe(false);
  });
  it('실행기 v24: 두 이름 기록은 늦은 것만, 계정 찾기는 영문 대소문자 무시(ASCII만)', () => {
    const ps = graphRunbookScript();
    expect(ps).toContain('i = $r }');
    expect(ps).toContain('$win = @{}; foreach ($key in @($latest.Keys))');
    expect(ps).toContain('$d = NKey $u.displayName; $n = NKey $name;');
    expect(ps.split("").every((ch) => ch.charCodeAt(0) < 128)).toBe(true);
  });
});

describe('R10U-9·R10U-4·R10U-5 글', () => {
  it("'이름 다름' 해결법은 관리자가 할 일과 관리자가 아니면 알려 달라는 말", () => {
    expect(FORMAL_NAME_FIX).toContain('관리자가 학생 통합 자료');
    expect(FORMAL_NAME_FIX).toContain('관리자가 아니면 관리자에게 알려 주세요');
    expect(FORMAL_NAME_FIX).not.toContain('(관리자)');
  });
  it('체크리스트: 정식 이름 알림 자리·미리 보기 글 토막·이름으로 보이는 알림', () => {
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).not.toContain('관리 첫 화면 노란 막대에 정식 이름');
    expect(all).toContain('파일·연결 탭 맨 위 노란 막대에 정식 이름 알림');
    expect(FORMAL_NAME_RULES).toContain('같은 학생을 확실히 찾지 못해 이어받지 않습니다');
    expect(FORMAL_NAME_RULES).not.toContain('formalName');
    expect(all).toContain('앱이 넣지 않은 사람 N명(이름, 모르면 메일)');
    expect(all).not.toContain('안내에 메일(앞 5명');
  });
});
