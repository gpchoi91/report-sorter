/**
 * 9회차 g1 시험: 정식 이름(학생 시트 비고 '정식 이름: …') 빈틈 고침.
 * R9C-1·R9F-7(분류 낱말 단위·길이로 이기지 않음·모호), R9C-2(비고 읽기), R9C-7(정식 이름 = 다른 학생 이름),
 * R9F-2(실행기 v24), R9F-3(새 학년도·다시 올리기 이어받기), R9F-5(계정 찾기), R9F-6(동아리·참여 명단·반 학생 정보 파일),
 * R9F-8·R9U-10(이름 다름 알림·쉼표 안내).
 * 이름은 모두 지어낸 가짜 이름이다. 학교 시스템에는 요청하지 않는다.
 */
import { FORMAL_NAME_FIX, FORMAL_NAME_HOWTO, FORMAL_RULE, formalNameFromNote, formalNoteIssue } from './studentName';
import { IStudent, classifyPath, matchStudentByName } from './classify';
import { parseStudents, studentSheetWarnings } from './roster';
import { buildTimetable } from './timetable';
import { studentsByName } from './enrollment';
import { formalCarryText, planSenCarry, readStudents, rowsForSheet, studentRecords } from './newYear';
import { GRAPH_RUNBOOK_VERSION, graphRunbookScript } from './graphRunbook';
import { ROSTER_OLD_RUNNER_TEXT, ROSTER_RUNBOOK_VERSION, rosterRunBlock } from './graphRunner';
import { accountNameFits, IStudentDetail } from './myClass';
import { sameName as accountSameName } from './enrollAccounts';
import { planClubCells, readClubColumn } from './clubRoster';
import { parseParticipants } from './participants';
import { mergeDetailList } from './midYear';
import { YEAR_STEPS } from './yearChecklist';

const st = (grade: number, cls: number, num: number, name: string, formalName?: string): IStudent => ({ grade, cls, num, name, ...(formalName ? { formalName } : {}) });

describe('R9C-2 비고에서 정식 이름 읽기: 같은 줄만, 빈 값·끊는 글자', () => {
  it("'정식 이름:' 뒤가 비면 다음 줄 글을 읽지 않는다", () => {
    expect(formalNameFromNote('정식 이름:\n전학 예정')).toBeUndefined();
    expect(formalNameFromNote('정식 이름:  \r\n상담 필요')).toBeUndefined();
    expect(formalNameFromNote('메모\n정식 이름: RIVEN SAMPLEO\n다음 줄')).toBe('RIVEN SAMPLEO');
  });
  it("'/'·'('에서 끊고, '-'·'없음'·글자 없는 값은 버린다", () => {
    expect(formalNameFromNote('정식 이름: MAPLE TESTNAME / 체육 면제')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식 이름: MAPLE TESTNAME (여권)')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식 이름: -')).toBeUndefined();
    expect(formalNameFromNote('정식 이름: 없음')).toBeUndefined();
    expect(formalNameFromNote('정식이름： 해당 없음')).toBeUndefined();
    expect(formalNameFromNote('정식 이름: ...')).toBeUndefined();
    expect(formalNameFromNote('정식 이름: X')).toBeUndefined();
  });
  it('8회차 규칙(쉼표·세미콜론·전각 콜론)은 그대로', () => {
    expect(formalNameFromNote('체육 면제, 정식 이름: MAPLE TESTNAME, 2학기 전입')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식이름：  Maple   Testname  ')).toBe('Maple Testname');
  });
  it('알릴 것: 값 없음·쉼표가 든 것 같음(R9U-10)', () => {
    expect(formalNoteIssue('정식 이름:')).toBe('empty');
    expect(formalNoteIssue('정식 이름: -')).toBe('empty');
    expect(formalNoteIssue('정식 이름: LIANE, ZHOUTEST')).toBe('comma');
    expect(formalNoteIssue('정식 이름: MAPLE TESTNAME, 체육 면제')).toBeUndefined();
    expect(formalNoteIssue('정식 이름: MAPLE TESTNAME')).toBeUndefined();
    expect(formalNoteIssue('체육 면제')).toBeUndefined();
  });
  it('학생 시트를 읽을 때 알림 줄(학번만 보이고 이름은 보이지 않음)', () => {
    const rows = [
      ['학번', '학년', '반', '번호', '이름', 'MS 계정', '동아리', '비고'],
      ['20101', 2, 1, 1, '가상학생', '', '', '정식 이름:\n상담'],
      ['20102', 2, 1, 2, '나가상', '', '', '정식 이름: LIANE, ZHOUTEST'],
      ['20103', 2, 1, 3, '라가', '', '', '정식 이름: 다가상'],
      ['20104', 2, 1, 4, '다가상', '', '', '']
    ] as (string | number)[][];
    const w = studentSheetWarnings(rows);
    expect(w.length).toBe(3);
    expect(w[0]).toContain('같은 줄에 이름이 없어 읽지 않은 학생이 1명 있습니다(학번 20101)');
    expect(w[1]).toContain('쉼표 앞까지만 읽은 학생이 1명 있습니다(학번 20102)');
    expect(w[2]).toContain('다른 학생의 이름(또는 정식 이름)과 같은 학생이 1명 있습니다(학번 20103)');
    w.forEach((x) => expect(x).not.toMatch(/가상학생|라가|다가상|LIANE/));
    expect(parseStudents(rows).map((s) => s.formalName)).toEqual([undefined, 'LIANE', '다가상', undefined]);
  });
  it('안내 글: 같은 줄·쉼표 넣지 않음·이어받기', () => {
    expect(FORMAL_NAME_HOWTO).toContain('정식 이름 안에는 쉼표를 넣지 않습니다(성과 이름 사이는 띄어쓰기)');
    expect(FORMAL_NAME_HOWTO).toContain('콜론 뒤 같은 줄에');
    expect(FORMAL_NAME_HOWTO).toContain('지금 학생 시트의 같은 학생 정식 이름을 이어받습니다');
  });
});

describe('R9C-1·R9F-7 보고서 분류: 영문 정식 이름은 낱말 단위, 길이로 이기지 않음', () => {
  const roster = [st(1, 1, 1, '가상일', 'MA LI'), st(1, 1, 2, '나가상'), st(1, 2, 3, '김가상'), st(1, 2, 4, '하가상', 'LI NA')];
  const who = (p: string): string | undefined => {
    const r = classifyPath(p, roster);
    return r.student && (r.student as IStudent).name;
  };
  it('다른 낱말 속 글자로는 정식 이름 학생이 되지 않는다', () => {
    expect(classifyPath('과제/나가상_drama lines 감상문.hwp', roster)).toEqual(expect.objectContaining({ reason: 'name' }));
    expect(who('과제/나가상_drama lines 감상문.hwp')).toBe('나가상');
    expect(who('Somalia 조사_나가상.hwp')).toBe('나가상');
    expect(classifyPath('과제/minimalism 발표.pptx', roster).reason).toBe('none');
    expect(classifyPath('과제/normalization 실습.xlsx', roster).reason).toBe('none');
    expect(who('김가상_Carolina 조사.hwp')).toBe('김가상');
  });
  it('학번만 있는 파일은 학번대로(충돌로 바뀌지 않음)', () => {
    const r = classifyPath('10102 drama lines.hwp', roster);
    expect(r.reason).toBe('id');
    expect((r.student as IStudent).name).toBe('나가상');
  });
  it('정식 이름 낱말이 이어지거나 붙여 쓴 한 낱말이면 그 학생', () => {
    expect(who('MA LI 감상문.hwp')).toBe('가상일');
    expect(who('ma_li-감상문.hwp')).toBe('가상일');
    expect(who('MaLi 보고서.hwp')).toBe('가상일');
    expect(who('보고서(Li Na).hwp')).toBe('하가상');
  });
  it('한 학생은 학생 시트 이름, 다른 학생은 정식 이름으로 걸리면 모호(손으로 고름)', () => {
    expect(matchStudentByName('나가상 MA LI 공동.hwp', roster)).toBeUndefined();
    expect(classifyPath('나가상 MA LI 공동.hwp', roster).reason).toBe('none');
  });
  it('학번 학생의 정식 이름이 경로에 있으면 학번대로, 다른 학생 정식 이름이면 충돌', () => {
    expect(classifyPath('10101 MA LI.hwp', roster).reason).toBe('id');
    expect(classifyPath('10102 MA LI.hwp', roster).reason).toBe('conflict');
  });
});

describe('R9C-7 한글 정식 이름이 다른 학생 이름과 같으면 모호', () => {
  const roster = [st(2, 1, 1, '라가', '나가상'), st(2, 1, 2, '나가상')];
  it('보고서 분류·이름 찾기 모두 한 명으로 정하지 않는다', () => {
    expect(matchStudentByName('나가상 보고서', roster)).toBeUndefined();
    expect(studentsByName(roster, '나가상').length).toBe(2);
    // 다른 이름은 그대로
    expect(matchStudentByName('라가 보고서', roster)!.student.num).toBe(1);
  });
});

describe('R9F-8·R9U-10 이름 다름 알림에 해결 방법', () => {
  it('분반 조회 알림 끝에 비고 정식 이름 안내', () => {
    const COURSE = [
      ['학년도', 2026],
      ['학기', 1],
      ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'],
      [2, 'A', 1, '가상과목', '', '가교사', 1, '', '', '탐A-가상', '가상과목(3)', '']
    ] as (string | number)[][];
    const ENROLL = [
      ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'],
      [2026, 1, '2학년', '1반', 1, 'MAPLE TESTNAME', '사회', '가상과목(3)', '탐A-가상']
    ] as (string | number)[][];
    const tt = buildTimetable(COURSE, ENROLL, [st(2, 1, 1, '가상학생')]);
    const w = tt.warnings.find((x) => x.indexOf('이름이 다른 학생') >= 0) || '';
    expect(w).toContain(FORMAL_NAME_FIX);
    expect(FORMAL_NAME_FIX).toContain("'학생' 시트 비고에 '정식 이름: MAPLE TESTNAME'처럼");
    // 비고에 적으면 알림이 사라진다
    expect(buildTimetable(COURSE, ENROLL, [st(2, 1, 1, '가상학생', 'MAPLE TESTNAME')]).warnings.join(' ')).not.toContain('이름이 다른 학생');
  });
});

describe('R9F-3 새 학년도·다시 올리기: 비고 정식 이름 이어받기', () => {
  const CUR = [
    ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'],
    ['20101', '2', '1', '1', '가상학생', '26_20101@test.example', '', '', '체육 면제, 정식 이름: MAPLE TESTNAME'],
    ['20102', '2', '1', '2', '나가상', '26_20102@test.example', '', '', ''],
    ['20103', '2', '1', '3', '다가상', '26_20103@test.example', '', '', '정식 이름: RIVEN SAMPLEO']
  ];
  const HEAD = CUR[0];
  it('같은 학년도 다시 올리기: 올린 비고에 정식 이름이 없으면 이어 붙인다(학생 시트 이름·정식 이름 어느 쪽으로 올려도)', () => {
    const up = [
      ['학번', '학년', '반', '번호', '이름', '비고'],
      ['20101', '2', '1', '1', '가상학생', '상담 있음'],
      ['20102', '2', '1', '2', '나가상', ''],
      ['20103', '2', '1', '3', 'Riven Sampleo', '']
    ];
    const list = readStudents(up).list;
    const c = planSenCarry(CUR, list, true);
    expect(c.formalCarried).toBe(2);
    expect(c.formalDropped).toBe(0);
    const rows = rowsForSheet(HEAD, studentRecords(list, undefined, c.senOf, c.formalOf)).rows;
    const note = (i: number): string => rows[i][HEAD.indexOf('비고')];
    expect(note(0)).toBe('상담 있음, 정식 이름: MAPLE TESTNAME');
    expect(note(1)).toBe('');
    expect(note(2)).toBe('정식 이름: RIVEN SAMPLEO');
    expect(formalCarryText(c)).toContain('정식 이름이 없는 학생 2명(학번 20101, 20103)은');
  });
  it('올린 비고에 정식 이름이 있으면 그 값을 쓴다', () => {
    const up = [
      ['학번', '학년', '반', '번호', '이름', '비고'],
      ['20101', '2', '1', '1', '가상학생', '정식 이름: MAPLE NEWNAME']
    ];
    const list = readStudents(up).list;
    const c = planSenCarry(CUR, list, true);
    expect(c.formalCarried).toBe(0);
    expect(rowsForSheet(HEAD, studentRecords(list, undefined, c.senOf, c.formalOf)).rows[0][HEAD.indexOf('비고')]).toBe('정식 이름: MAPLE NEWNAME');
  });
  it('새 학년도: 이름과 지난 학년으로만 찾은 학생은 이어받되 확인해 달라고 알리고, 찾지 못한 학생은 다시 적으라고 알린다(3학년 졸업생은 세지 않음)', () => {
    const up = [
      ['학번', '학년', '반', '번호', '이름'],
      ['30105', '3', '1', '5', '가상학생']
    ];
    const list = readStudents(up).list;
    const c = planSenCarry(CUR, list, false);
    expect(c.formalCarried).toBe(1);
    expect(c.formalByName).toBe(1);
    expect(c.formalDropped).toBe(1);
    const t = formalCarryText(c) || '';
    expect(t).toContain('1명(새 학번 30105)은 이름과 지난 학년으로만 찾았으니');
    expect(t).toContain("1명(지난 학번 20103)은 새 명단에서 같은 학생을 확실히 찾지 못해 이어받지 않습니다");
  });
  it('지금 시트에 정식 이름이 없으면 알리지 않는다', () => {
    const c = planSenCarry([HEAD, ['20102', '2', '1', '2', '나가상', '', '', '', '']], readStudents([['학번', '이름'], ['20102', '나가상']]).list, true);
    expect(formalCarryText(c)).toBeUndefined();
  });
});

describe('R9F-2 실행기 학생 명단 맞추기 v24: 비고의 정식 이름도 같은 학생', () => {
  const ps = graphRunbookScript();
  it('버전과 다시 준비 안내', () => {
    expect(GRAPH_RUNBOOK_VERSION).toBe(27);
    expect(ROSTER_RUNBOOK_VERSION).toBe(24);
    expect(rosterRunBlock({ runbookVersion: 23 })).toBe(ROSTER_OLD_RUNNER_TEXT);
    expect(ROSTER_OLD_RUNNER_TEXT).toContain('비고에 정식 이름을 적은 학생을 다른 학생으로 보고');
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).toContain(`실행 프로그램 v${ROSTER_RUNBOOK_VERSION}부터 같은 규칙으로 정식 이름을 봅니다`);
  });
  it('runbook: 비고 열을 읽고, 학번 + (학생 시트 이름 또는 정식 이름)으로 같은 학생을 찾고, 한 줄을 두 번 빼지 않는다', () => {
    expect(/[^ -~\r\n\t]/.test(ps)).toBe(false);
    expect(ps).toContain("elseif ($t -eq $RW.note -and -not $f.ContainsKey('b')) { $f.b = $c }");
    expect(ps).toContain('$fn = Formal-Of $row[$ci.b]');
    expect(ps).toContain('formal = $fn })');
    expect(ps).toContain('(Five $_.g $_.c $_.n) -eq $m.id -and (Same-Student $_ $m.name)');
    expect(ps).not.toContain('(Sq $_.name) -eq (Sq $m.name)');
    expect(ps).toContain('if (@($dels | Where-Object { $_.r -eq $x.r }).Count -eq 0)');
    expect(ps).toContain('function NKey($s)');
    expect(ps).toContain('.ToLowerInvariant()');
  });
  it('정식 이름 규칙은 앱과 같은 글(ROSTERWORDS로 넘김)', () => {
    const m = /K '([A-Za-z0-9+/=]+)'\)\)\s*\nfunction Sq/.exec(ps);
    expect(m).toBeTruthy();
    const words = JSON.parse(Buffer.from(m![1], 'base64').toString('utf8'));
    expect(words.note).toBe('비고');
    expect(words.formalRe).toBe(FORMAL_RULE.re);
    expect(words.formalEnd).toBe(FORMAL_RULE.end);
    expect(words.formalBlank).toEqual(FORMAL_RULE.blank);
    expect(words.formalLetter).toBe(FORMAL_RULE.letter);
    // .NET 정규식에서도 같은 뜻인 문법만 쓴다(룩비하인드·유니코드 속성·u 깃발 없음)
    expect(FORMAL_RULE.re + FORMAL_RULE.end + FORMAL_RULE.letter).not.toMatch(/\(\?<|\\p\{|\\u\{/);
  });
});

describe('R9F-5 계정 찾기·맞추기도 정식 이름을 본다', () => {
  it('찾은 계정 표시 이름이 정식 이름이어도 맞음(대소문자 무시)', () => {
    expect(accountNameFits('20101 MAPLE TESTNAME', '가상학생', 'Maple Testname')).toBe(true);
    expect(accountNameFits('20101 가상학생', '가상학생')).toBe(true);
    expect(accountNameFits('20101 MAPLE TESTNAME', '가상학생')).toBe(false);
    expect(accountNameFits('20101 OTHER NAME', '가상학생', 'MAPLE TESTNAME')).toBe(false);
  });
  it('학생 명단 ↔ 계정 맞춰 보기의 이름 비교: 명단 줄을 주면 정식 이름도', () => {
    const u = { displayName: '26_20101 MAPLE TESTNAME' };
    expect(accountSameName(u, { name: '가상학생', formalName: 'MAPLE TESTNAME' })).toBe(true);
    expect(accountSameName(u, '가상학생')).toBe(false);
    expect(accountSameName(u, { name: '가상학생' })).toBe(false);
  });
});

describe('R9F-6 동아리 올리기·참여 명단·반 학생 정보 파일', () => {
  it('동아리 칸 맞추기: 학생 시트 비고의 정식 이름으로 올려도 그 줄에 쓴다', () => {
    const col = readClubColumn([
      ['학번', '이름', '동아리', '비고'],
      ['20101', '가상학생', '', '정식 이름: MAPLE TESTNAME'],
      ['20102', '나가상', '', '']
    ])!;
    expect(col.list[0].formalName).toBe('MAPLE TESTNAME');
    const p = planClubCells(col.list, [
      { id: '20101', name: 'Maple Testname', club: '가상동아리' },
      { id: '20102', name: 'MAPLE TESTNAME', club: '가상동아리' }
    ]);
    expect(p.changes.map((c) => [c.row.id, c.text])).toEqual([['20101', '가상동아리']]);
    expect(p.mismatch.map((m) => m.id)).toEqual(['20102']);
  });
  it('참여 명단: 띄어 쓴 영문 정식 이름도 한 학생, 겹치면 묻는다', () => {
    const roster = [st(2, 1, 1, '가상학생', 'MAPLE TESTNAME'), st(2, 1, 2, '나가상'), st(2, 1, 3, '라가', '나가상')];
    const r = parseParticipants('MAPLE TESTNAME 다른가상\n나가상', roster);
    expect(r.found.map((s) => (s as IStudent).name)).toEqual(['가상학생']);
    expect(r.unknown).toEqual(['다른가상']);
    expect(r.ambiguous.map((a) => [a.name, a.candidates.map((c) => c.num)])).toEqual([['나가상', [2, 3]]]);
    expect(parseParticipants('maple testname', roster).found.length).toBe(1);
    // 학번 + 정식 이름 줄은 학번 학생 그대로
    expect(parseParticipants('20101 MAPLE TESTNAME', roster).found.map((s) => (s as IStudent).name)).toEqual(['가상학생']);
  });
  it('반 학생 정보 파일 합치기: 같은 학번 줄이 학생 시트 이름이고 올린 이름이 정식 이름이면 같은 학생(명단을 줄 때만)', () => {
    const prev: IStudentDetail[] = [{ id: '20101', grade: 2, cls: 1, num: 1, name: '가상학생' }];
    const up: IStudentDetail[] = [{ id: '20101', grade: 2, cls: 1, num: 1, name: 'MAPLE TESTNAME', phone: '010-0000-0000' }];
    expect(mergeDetailList(prev, up).changes[0].kind).toBe('conflict');
    const m = mergeDetailList(prev, up, [st(2, 1, 1, '가상학생', 'MAPLE TESTNAME')]);
    expect(m.changes[0].kind).toBe('update');
    expect(m.students.length).toBe(1);
    expect(m.students[0].name).toBe('가상학생');
    // 명단의 그 학번 학생 이름이 아니면 그대로 충돌
    expect(mergeDetailList(prev, up, [st(2, 1, 1, '가상학생')]).changes[0].kind).toBe('conflict');
  });
});
