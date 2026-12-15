/**
 * 8회차 더하기(g3) 시험: A 정식 이름(외국 이름) 맞추기, E 운영 배포 순서 글.
 * 이름은 모두 지어낸 가짜 이름이다. 학교 시스템에는 요청하지 않는다.
 */
import * as fs from 'fs';
import * as path from 'path';
import {
  FORMAL_NAME_EXAMPLE,
  FORMAL_NAME_HOWTO,
  formalNameFromNote,
  maskName,
  sameStudentName,
  sameStudentNames,
  studentNameKey,
  studentNameKeys
} from './studentName';
import { parseStudents } from './roster';
import { buildTimetable, searchStudentsAll } from './timetable';
import { IStudent, classifyPath, maskStudents } from './classify';
import { IStudentDetail, mergeClassStudents, sameStudent, unmatchedMoves, applyEnrollment } from './myClass';
import { photoFor, rosterCheckOf, PhotoIndex } from './studentPhotos';
import { identify, findTable, parseResponses } from './survey';
import { studentsByName } from './enrollment';
import { planSenColumn } from './midYear';
import { DEPLOY_ORDER, FORMAL_NAME_RULES, TEAMS_TAB_NOTE, YEAR_STEPS } from './yearChecklist';
import { handoverFacts } from './handoverDoc';

const ROOT = path.join(__dirname, '../../../..');
const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');

describe('A 비고에서 정식 이름 읽기', () => {
  it("'정식 이름:' 뒤 값을 읽는다(콜론 앞뒤 띄어쓰기·전각 콜론·'정식이름' 허용)", () => {
    expect(formalNameFromNote('정식 이름: MAPLE TESTNAME')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식 이름 :MAPLE TESTNAME')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식이름：  Maple   Testname  ')).toBe('Maple Testname');
  });
  it('비고에 다른 글이 같이 있어도 쉼표·세미콜론·줄바꿈 앞까지만 읽는다', () => {
    expect(formalNameFromNote('체육 면제, 정식 이름: MAPLE TESTNAME, 2학기 전입')).toBe('MAPLE TESTNAME');
    expect(formalNameFromNote('정식 이름: RIVEN SAMPLEO; 상담 있음')).toBe('RIVEN SAMPLEO');
    expect(formalNameFromNote('메모 한 줄\n정식 이름: RIVEN SAMPLEO\n다음 줄')).toBe('RIVEN SAMPLEO');
    expect(formalNameFromNote('정식 이름: RIVEN SAMPLEO，다른 글')).toBe('RIVEN SAMPLEO');
  });
  it('없거나 값이 비면 undefined', () => {
    expect(formalNameFromNote('')).toBeUndefined();
    expect(formalNameFromNote(undefined)).toBeUndefined();
    expect(formalNameFromNote('체육 면제')).toBeUndefined();
    expect(formalNameFromNote('정식 이름: , 다른 글')).toBeUndefined();
    expect(formalNameFromNote('정식 이름 확인 필요')).toBeUndefined();
  });
});

describe('A 이름 비교 공통 규칙', () => {
  const s = { name: '가상학생', formalName: 'MAPLE TESTNAME' };
  it('영문 대소문자·띄어쓰기 차이는 같게 본다', () => {
    expect(studentNameKey('  Maple   Testname ')).toBe('mapletestname');
    expect(sameStudentName(s, 'maple testname')).toBe(true);
    expect(sameStudentName(s, 'MAPLE  TESTNAME')).toBe(true);
    expect(sameStudentName(s, '가상 학생')).toBe(true);
  });
  it('한글은 모은 꼴(NFC)로 맞춘다', () => {
    expect(sameStudentName(s, '가상학생'.normalize('NFD'))).toBe(true);
  });
  it('다른 이름·빈 이름은 다름', () => {
    expect(sameStudentName(s, 'MAPLE OTHERNAME')).toBe(false);
    expect(sameStudentName(s, '')).toBe(false);
    expect(sameStudentName({ name: '가상학생' }, 'MAPLE TESTNAME')).toBe(false);
  });
  it('열쇠 목록과 두 기록 비교', () => {
    expect(studentNameKeys(s)).toEqual(['가상학생', 'mapletestname']);
    expect(sameStudentNames(s, { name: 'maple testname' })).toBe(true);
    expect(sameStudentNames({ name: '나가상' }, s)).toBe(false);
  });
});

const STUDENT_SHEET = [
  ['학번', '학년', '반', '번호', '이름', 'MS 계정', '동아리', '비고'],
  ['20101', 2, 1, 1, '가상학생', '26_20101@test.example', '', '체육 면제, 정식 이름: MAPLE TESTNAME'],
  ['20102', 2, 1, 2, '나가상', '26_20102@test.example', '', ''],
  ['20103', 2, 1, 3, '다가상', '26_20103@test.example', '', '정식 이름: RIVEN SAMPLEO']
] as (string | number)[][];

describe('A 학생 시트를 읽을 때 비고의 정식 이름을 담는다', () => {
  it('formalName에 담고 비고의 다른 글은 담지 않는다', () => {
    const st = parseStudents(STUDENT_SHEET);
    expect(st.map((x) => [x.name, x.formalName])).toEqual([
      ['가상학생', 'MAPLE TESTNAME'],
      ['나가상', undefined],
      ['다가상', 'RIVEN SAMPLEO']
    ]);
  });
  it('비고 열이 없어도 읽는다', () => {
    const st = parseStudents([['학번', '이름'], ['20101', '가상학생']]);
    expect(st[0].formalName).toBeUndefined();
  });
});

const COURSE = [
  ['학년도', 2026],
  ['학기', 1],
  ['학년', '블록', '이동반', '과목명', '약칭', '교사', '수강 인원', '비고', '확인', '개설강의실', '개설과목', '표시 과목'],
  [2, 'A', 1, '가상과목', '', '가교사', 3, '', '', '탐A-가상', '가상과목(3)', '']
] as (string | number)[][];
const ENROLL = [
  ['학년도', '학기', '계열/학년/학과', '반', '번호', '성명', '편제명', '개설과목(학점)', '개설강의실'],
  [2026, 1, '2학년', '1반', 1, 'Maple  Testname', '사회', '가상과목(3)', '탐A-가상'],
  [2026, 1, '2학년', '1반', 2, '나가상', '사회', '가상과목(3)', '탐A-가상'],
  [2026, 1, '2학년', '1반', 3, '라가상', '사회', '가상과목(3)', '탐A-가상']
] as (string | number)[][];

describe('A 분반 조회(수강 시트 ↔ 학생 시트)', () => {
  const tt = buildTimetable(COURSE, ENROLL, parseStudents(STUDENT_SHEET));
  it('수강 시트 이름이 정식 이름이면 계정을 붙이고 화면에는 학생 시트 이름', () => {
    const s = tt.byId['20101'];
    expect(s.name).toBe('가상학생');
    expect(s.email).toBe('26_20101@test.example');
    expect(s.formalName).toBe('MAPLE TESTNAME');
    expect(s.courses.length).toBe(1);
  });
  it("정식 이름으로 맞은 학생은 '이름 다름' 알림에 들지 않고, 정말 다른 이름만 알린다", () => {
    const w = tt.warnings.join('\n');
    expect(w).toContain('이름이 다른 학생이 1명');
    expect(w).toContain('20103');
    expect(w).not.toContain('20101');
    expect(tt.byId['20103'].email).toBeUndefined();
  });
  it('같은 학번의 두 줄이 학생 시트 이름·정식 이름으로 나뉘어도 번호 중복으로 보지 않는다', () => {
    const t2 = buildTimetable(COURSE, ENROLL.concat([[2026, 1, '2학년', '1반', 1, '가상학생', '국어', '가상과목(3)', '탐A-가상']]), parseStudents(STUDENT_SHEET));
    expect(t2.warnings.join('\n')).not.toContain('같은 학번에 다른 이름');
  });
  it('학생 찾기는 정식 이름으로도 된다(대소문자 무시)', () => {
    expect(searchStudentsAll(tt, 'maple').map((s) => s.id)).toEqual(['20101']);
    expect(searchStudentsAll(tt, '가상학생').map((s) => s.id)).toEqual(['20101']);
  });
});

describe('A 우리 반(상세 줄·학적변동)', () => {
  const roster = parseStudents(STUDENT_SHEET);
  it('상세 줄 이름이 정식 이름이면 같은 학생으로 붙인다(mismatch 없음)', () => {
    const details: IStudentDetail[] = [{ id: '20101', grade: 2, cls: 1, num: 1, name: 'MAPLE TESTNAME', phone: '010-0000-0000' }];
    const list = mergeClassStudents(roster, details, 2, 1);
    const s = list.find((x) => x.id === '20101')!;
    expect(s.name).toBe('가상학생');
    expect(s.phone).toBe('010-0000-0000');
    expect(s.mismatch).toBeUndefined();
    expect(list.some((x) => x.staleOf)).toBe(false);
    expect(sameStudent(details[0], s)).toBe(true);
  });
  it('학적변동 나가는 기록이 정식 이름이어도 그 학생에게 붙는다', () => {
    const base = mergeClassStudents(roster, undefined, 2, 1);
    const moves = [{ kind: '전출', id: '20101', name: 'maple testname', outDate: '2026-03-02', inDate: '' }];
    expect(unmatchedMoves(base, moves, 2, 1)).toEqual([]);
    const after = applyEnrollment(base, moves, 2, 1, '2026-04-01');
    expect(after.find((x) => x.id === '20101')!.left).toBeTruthy();
  });
});

describe('A 학생 사진', () => {
  const roster = parseStudents(STUDENT_SHEET);
  const ok = rosterCheckOf(roster);
  const item = (id: string): { id: string; name: string; type: 'image/jpeg' } => ({ id, name: `${id}.jpg`, type: 'image/jpeg' });
  it('정식 이름으로 물어도 학생 시트 이름 사진을 찾는다', () => {
    const idx: PhotoIndex = { '20101_가상학생': item('a') };
    expect(ok('20101', 'MAPLE TESTNAME')).toBe(true);
    expect(photoFor(idx, ok, '20101', 'MAPLE TESTNAME')!.id).toBe('a');
    expect(photoFor(idx, ok, '20101', '가상학생')!.id).toBe('a');
  });
  it("'학번_정식 이름' 파일도 쓰고(대소문자 무시), 다른 이름이면 붙이지 않는다", () => {
    const idx: PhotoIndex = { '20101_mapletestname': item('b') };
    expect(photoFor(idx, ok, '20101', '가상학생')!.id).toBe('b');
    expect(photoFor({ '20101': item('c') }, ok, '20101', '다른이름')).toBeUndefined();
  });
});

describe('A 보고서 분류·가리기', () => {
  const roster: IStudent[] = parseStudents(STUDENT_SHEET);
  it('파일 이름에 정식 이름만 있어도 그 학생으로 분류', () => {
    const r = classifyPath('과제/maple_testname 보고서.hwp', roster);
    expect(r.reason).toBe('name');
    expect(r.grade).toBe(2);
    expect((r.student as IStudent).name).toBe('가상학생');
  });
  it('학번과 정식 이름이 같이 있으면 충돌로 보지 않는다', () => {
    expect(classifyPath('20101 MAPLE TESTNAME.hwp', roster).reason).toBe('id');
  });
  it('maskName: 대소문자·띄어쓰기·밑줄 차이를 무시하고 모두 바꾼다', () => {
    expect(maskName('a MAPLE_testname b maple  TESTNAME', 'Maple Testname', '#')).toBe('a # b #');
    expect(maskName('MAPLE TEST', 'Maple Testname', '#')).toBe('MAPLE TEST');
    expect(maskName('abc', 'a', '#')).toBe('abc');
  });
  it('밖으로 보낼 글에서 정식 이름도 가린다', () => {
    const t = maskStudents('Maple  Testname 의 보고서, 가상학생', roster);
    expect(t).not.toMatch(/maple/i);
    expect(t).not.toContain('가상학생');
  });
});

describe('A 설문·학적변동·센스쿨 올리기', () => {
  const roster = parseStudents(STUDENT_SHEET);
  const HEAD = ['ID', '시작 시간', '완료 시간', '전자 메일', '이름', '학번', '질문'];
  const cols = parseResponses(findTable([{ name: 'S', rows: [HEAD] }])!, roster).cols;
  it('설문: 학번으로 찾은 학생의 이름 칸이 정식 이름이면 확인 필요로 보지 않는다', () => {
    expect(identify(['1', '', '', 'anonymous', 'maple testname', '20101', 'x'], cols, roster).mismatch).toBeUndefined();
    expect(identify(['1', '', '', 'anonymous', '엉뚱한이름', '20101', 'x'], cols, roster).mismatch).toBeTruthy();
  });
  it('설문: 이름만 적은 응답도 정식 이름으로 찾는다', () => {
    const r = identify(['1', '', '', 'anonymous', 'RIVEN SAMPLEO', '', 'x'], cols, roster);
    expect(r.student && (r.student as IStudent).name).toBe('다가상');
  });
  it('학적변동: 성명이 정식 이름이어도 명단 학생을 찾는다', () => {
    expect(studentsByName(roster, 'Riven Sampleo').map((s) => s.name)).toEqual(['다가상']);
  });
  it("센스쿨 계정 올리기: 이름 칸이 정식 이름이면 '이름이 다름'으로 건너뛰지 않는다", () => {
    const rows = STUDENT_SHEET.map((r) => r.map((v) => String(v))).map((r, i) => (i === 0 ? r.concat('센스쿨 계정') : r.concat('')));
    const plan = planSenColumn(rows, [
      { id: '20101', name: 'MAPLE TESTNAME', value: 'sen-a', clear: false, row: 2 },
      { id: '20102', name: '엉뚱한이름', value: 'sen-b', clear: false, row: 3 }
    ]);
    expect(plan.changes.length).toBe(1);
    expect(plan.skipped).toEqual([{ id: '20102', why: '이름이 다름' }]);
  });
});

describe('A 비고 적는 법 안내', () => {
  it('예시는 가짜 이름이고, 양식 작성 방법·체크리스트·인수인계·관리 안내에 들어간다', () => {
    expect(FORMAL_NAME_EXAMPLE).toBe('정식 이름: MAPLE TESTNAME');
    expect(FORMAL_NAME_HOWTO).toContain(FORMAL_NAME_EXAMPLE);
    const tpl = src('src/webparts/reportSorter/services/newYearTemplate.ts');
    expect(tpl).toContain('`비고(정식 이름): ${FORMAL_NAME_HOWTO}`');
    expect((tpl.match(/FORMAL_NAME_EXAMPLE\}/g) || []).length).toBeGreaterThanOrEqual(2);
    const step = YEAR_STEPS.find((s) => s.id === 'rosterStudents')!;
    expect(JSON.stringify(step.cautions)).toContain('정식 이름: MAPLE TESTNAME');
    const f = handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@test.example', dataFolder: 'D', appRootFolder: 'R' });
    // 9회차: 양식에 넣지 않는 나머지 규칙(FORMAL_NAME_RULES)을 뒤에 붙임
    expect(f.find((x) => x.label === '학생 정식 이름(외국 이름)')!.value).toBe(`${FORMAL_NAME_HOWTO} ${FORMAL_NAME_RULES}`);
    expect(src('src/webparts/reportSorter/components/AdminGuide.tsx')).toContain('{FORMAL_NAME_EXAMPLE}');
  });
  it('수강 시트 이름을 비교하는 곳은 공통 함수를 쓴다(공백만 빼고 비교하던 옛 코드가 남지 않음)', () => {
    const C = 'src/webparts/reportSorter/';
    expect(src(`${C}services/timetable.ts`)).not.toMatch(/sq\(r\.name\) !== sq\(name\)/);
    expect(src(`${C}services/processor.ts`)).toContain('sameStudentNames(r, s as IStudent)');
    expect(src(`${C}components/EnrollmentView.tsx`)).toContain('!sameStudentName(st, e.name)');
    expect(src(`${C}components/MyClassView.tsx`)).toContain('sameStudentName(s, c.name)');
  });
});

describe('E 운영 배포 순서', () => {
  it('버전 숫자 맞추기 → 운영 배포(웹·API) → 팀즈 앱 점검·정보에서 버전 확인, sppkg는 올리지 않음', () => {
    // 'Teams'·'SharePoint'로 통일(R9U-9), sppkg는 2026-12-15에 2.4.0을 한 번 올린 뒤 그대로(R9F-9)
    expect(TEAMS_TAB_NOTE).toBe(
      'Teams 탭은 운영 웹 주소를 여는 탭이라 웹을 올리면 같은 버전이 됩니다. SharePoint 앱 카탈로그의 report-sorter.sppkg는 예전 SharePoint 웹 파트용이라 올리지 않습니다(2026-12-15에 2.4.0을 한 번 올려 둔 뒤 그대로).'
    );
    ['package.json', 'package-lock.json', 'config/package-solution.json', 'version.ts', '‘운영 배포 / 되돌리기’', '웹과 API', '점검·정보의 앱 버전', TEAMS_TAB_NOTE].forEach((w) => expect(DEPLOY_ORDER).toContain(w));
    expect(DEPLOY_ORDER).not.toContain('④');
    expect(DEPLOY_ORDER).not.toContain('SharePoint용 앱');
    expect(DEPLOY_ORDER).not.toContain('‘배포’를 누릅니다');
    const order = ['①', '②', '③'].map((n) => DEPLOY_ORDER.indexOf(n));
    expect(order.every((x, i) => x >= 0 && (i === 0 || x > order[i - 1]))).toBe(true);
    expect(DEPLOY_ORDER).not.toContain('손으로');
    // 앱이 버전 차이를 알리는지에 대한 말은 넣지 않는다(배포 순서만)
    expect(DEPLOY_ORDER).not.toContain('알려');
  });
  it('체크리스트·인수인계·README·release.yml에 같은 순서가 들어가고 옛 말이 없다', () => {
    const deploy = YEAR_STEPS.find((s) => s.id === 'deploy')!;
    expect(deploy.cautions).toContain(DEPLOY_ORDER);
    const all = JSON.stringify(YEAR_STEPS);
    expect(all).not.toContain('손으로 올립니다');
    expect(all).not.toContain('앱이 따로 알려 주지 않습니다');
    // 앱 카탈로그 글은 '올리지 않는다'는 설명뿐(올리기·배포·버전 칸 확인 단계 없음)
    expect(all).not.toMatch(/sppkg를[^.]*(올리고|다시 올립니다)/);
    expect(all).not.toContain('SharePoint용 앱');
    expect(all).not.toContain('앱 카탈로그의 report-sorter 앱 버전 칸');
    const f = handoverFacts({ rootFolder: '보고서', feedbackEmail: 'boss@test.example', dataFolder: 'D', appRootFolder: 'R' });
    const dep = f.find((x) => x.label === '소스와 배포')!.value;
    expect(dep).toContain(DEPLOY_ORDER);
    expect(dep).not.toContain('손으로');
    const readme = src('README.md');
    expect(readme).toContain('### 운영 배포 순서');
    expect(readme).not.toContain('SharePoint용 앱');
    expect(readme).not.toContain('같은 버전 sppkg');
    expect(readme).toContain('3. **확인**: Teams를 완전히 닫았다 다시 연 뒤(몇 분 걸릴 수 있음) Teams 앱에서 ⚙️ 관리 › 점검·정보의 앱 버전');
    expect(readme).toContain('`report-sorter.sppkg`는 예전 SharePoint 웹 파트용이라 올리지 않습니다');
    expect(readme).toContain('`package-lock.json`');
    const rel = src('.github/workflows/release.yml');
    expect(rel).not.toContain('손으로');
    expect(rel).not.toContain('SharePoint용 앱');
    expect(rel).not.toContain('SP_VER');
    expect(rel).toContain('report-sorter.sppkg는 예전 SharePoint 웹 파트용이라 올리지 않습니다');
    expect(rel).toContain('버전 숫자 맞추기(package.json·package-lock.json·config/package-solution.json·services/version.ts)');
  });
});
