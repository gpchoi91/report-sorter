/* eslint-disable max-lines */
import { IStudent } from './classify';
import { INyStudent, detectKind, fieldOfHeader, readStudents } from './newYear';
import {
  IDirStudent,
  ISaGroup,
  ISaPlan,
  ISaPerson,
  ISaPlanInput,
  buildPlan,
  classOfGroup,
  domainProblem,
  findGroupByText,
  groupEditable,
  groupViaExchange,
  licenseShort,
  parseLicenses,
  isTeamGroup,
  passwordProblem,
  planCounts,
  renameDisplay,
  restrictPlan,
  rosterLooksNew,
  targetUpn,
  profileBody,
  splitKoreanName,
  withRosterName,
  rosterNameOf,
  reclassText,
  displayNameOf,
  guessNameFormat,
  newMailProblem,
  groupLicenseNotes,
  groupLicensedSchool,
  yearMismatch
} from './studentAccounts';
import {
  ISaDeps,
  ISaHistory,
  ISaItem,
  ISaRun,
  SA_LOCK_MS,
  SaBusyError,
  SaCall,
  applySaPlan,
  exchangeScript,
  ACCOUNT_LIST_HEADERS,
  UPLOAD_HEADERS,
  UPLOAD_HELP,
  accountList,
  accountListRows,
  checkAlias,
  itemsOf,
  createBody,
  loadClassGroups,
  loadDirStudents,
  loadGroupUserIds,
  loadSkus,
  needsPassword,
  othersRunning,
  pushRun,
  recheckRun,
  resultRows,
  rollbackSaRun,
  rollbackTargetRun,
  runningNow,
  saErrText
} from './studentAccountsApply';

// 학생 계정(M365) 학년 전환: 잘못 바뀌는 계정·그룹 빠짐·되돌리기 실패·중간 끊김 등 오류 상황 집중 시험

const D = 'daejin.sen.hs.kr';
const pad = (n: number): string => String(n).padStart(2, '0');
const sid = (g: number, c: number, n: number): string => `${g}${pad(c)}${pad(n)}`;
const ny = (g: number, c: number, n: number, name: string, raw: { [k: string]: string } = {}, email?: string, row?: number): INyStudent => ({
  grade: g,
  cls: c,
  num: n,
  name,
  id: sid(g, c, n),
  email,
  row: row === undefined ? g * 1000 + c * 50 + n : row,
  raw
});
const up = (yy: number, id: string): string => `${pad(yy)}_${id}@${D}`;
const cur = (g: number, c: number, n: number, name: string, yy = 26): IStudent => ({ grade: g, cls: c, num: n, name, email: up(yy, sid(g, c, n)) });
const acct = (upn: string, displayName: string, extra: Partial<IDirStudent> = {}): IDirStudent => ({ id: `u-${upn}`, userPrincipalName: upn, displayName, ...extra });
const grp = (name: string, extra: Partial<ISaGroup> = {}): ISaGroup => ({ id: `g-${name}`, displayName: name, securityEnabled: true, mailEnabled: false, groupTypes: [], ...extra });
const mem = (d: IDirStudent): { id: string; userPrincipalName: string; displayName: string } => ({ id: d.id, userPrincipalName: d.userPrincipalName, displayName: d.displayName });
const input = (over: Partial<ISaPlanInput>): ISaPlanInput => ({ year: 2027, domain: D, nameFormat: 'name', list: [], current: [], dir: [], groupOf: {}, members: {}, acceptByName: true, ...over });
const act = (p: ISaPlan): string[] => p.students.map((s) => s.action);

// ======================= 1. 학생 찾기: 엉뚱한 계정을 바꾸지 않기 =======================

describe('찾기: 지난 계정 열', () => {
  const a = acct(up(26, '10101'), '김하나');
  test('이름이 같으면 그 계정 주소 바꾸기', () => {
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(p.students[0]).toMatchObject({ action: 'rename', userId: a.id, toUpn: up(27, '20305') });
  });
  test('이름이 다르면 확인 필요(후보로 보여 줌)', () => {
    const p = buildPlan(input({ list: [ny(2, 3, 5, '박둘', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(p.students[0].action).toBe('conflict');
    expect(p.students[0].candidates).toEqual([a]);
  });
  test('대문자·앞뒤 빈칸이 있어도 찾음', () => {
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: `  ${a.userPrincipalName.toUpperCase()} ` })], dir: [a] }));
    expect(p.students[0].action).toBe('rename');
  });
  test('열 이름이 「이전 계정」「작년 메일」이어도 읽음', () => {
    expect(act(buildPlan(input({ list: [ny(2, 3, 5, '김하나', { '이전 계정': a.userPrincipalName })], dir: [a] })))).toEqual(['rename']);
    expect(act(buildPlan(input({ list: [ny(2, 3, 5, '김하나', { '작년 메일': a.userPrincipalName })], dir: [a] })))).toEqual(['rename']);
  });
  test('학교 계정에 없는 주소면 못 찾음(새로 만들지 않음)', () => {
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: 'nope@daejin.sen.hs.kr' })], dir: [a] }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.students[0].why).toContain('찾지 못했습니다');
  });
  test('다른 도메인 계정은 보지 않음', () => {
    const other = acct('26_10101@other.kr', '김하나');
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: other.userPrincipalName })], dir: [other] }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test('@가 없는 값은 무시하고 이름으로 찾기', () => {
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: '10101' })], dir: [a] }));
    expect(p.students[0]).toMatchObject({ action: 'rename', byName: true });
  });
  test('못 찾았지만 이미 새 주소 계정(같은 이름)이 있으면 그대로', () => {
    const done = acct(up(27, '20305'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: 'gone@daejin.sen.hs.kr' })], dir: [done] }));
    expect(p.students[0].action).toBe('keep');
  });
  test('표시 이름이 「10101 김하나」여도 이름 맞음', () => {
    const b = acct(up(26, '10101'), '10101 김하나');
    expect(act(buildPlan(input({ list: [ny(2, 3, 5, '김하나', { 지난계정: b.userPrincipalName })], dir: [b] })))).toEqual(['rename']);
  });
  test('이름에 숫자로 구분한 같은 이름(김민준2)도 구분', () => {
    const m1 = acct(up(26, '10101'), '김민준1');
    const m2 = acct(up(26, '10102'), '김민준2');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김민준2', { 지난계정: m2.userPrincipalName })], dir: [m1, m2] })))).toEqual(['rename']);
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김민준2', { 지난계정: m1.userPrincipalName })], dir: [m1, m2] })))).toEqual(['conflict']);
    // 이름으로만 찾을 때도 김민준1을 김민준2로 잡지 않음
    expect(buildPlan(input({ list: [ny(2, 1, 1, '김민준2')], dir: [m1, m2] })).students[0].userId).toBe(m2.id);
  });
  test('명단 이름에 빈칸·괄호가 있어도 이름 맞음', () => {
    expect(act(buildPlan(input({ list: [ny(2, 3, 5, '김 하나', { 지난계정: a.userPrincipalName })], dir: [a] })))).toEqual(['rename']);
    expect(act(buildPlan(input({ list: [ny(2, 3, 5, '김하나(A)', { 지난계정: a.userPrincipalName })], dir: [a] })))).toEqual(['rename']);
  });
});

describe('찾기: 계정 열·지난 학번 열', () => {
  const a = acct(up(26, '10101'), '김하나');
  test('계정 열이 지금 계정이면 그 계정', () => {
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', {}, a.userPrincipalName)], dir: [a] })))).toEqual(['rename']);
  });
  test('계정 열 계정 이름이 다르면 확인 필요', () => {
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '이셋', {}, a.userPrincipalName)], dir: [a] })))).toEqual(['conflict']);
  });
  test('계정 열이 새 주소와 같으면 이미 바뀐 것으로', () => {
    const done = acct(up(27, '20101'), '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', {}, done.userPrincipalName)], dir: [done] })))).toEqual(['keep']);
  });
  test('지난 학번 주소 규칙으로 찾은 계정 이름이 다르면 확인 필요', () => {
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '이셋', { 지난학번: '10101' })], dir: [a] })))).toEqual(['conflict']);
  });
  test('지난 학번이 앱 명단의 다른 학생이면 확인 필요', () => {
    const c = cur(1, 1, 1, '박넷');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [c], dir: [acct('99_x@' + D, '박넷')] }));
    expect(p.students[0].action).toBe('conflict');
  });
  test('명단이 이미 새 학년도면 앱 명단으로 지난 학번을 찾지 않음', () => {
    const legacy = acct('s10101@' + D, '김하나');
    const c: IStudent = { grade: 1, cls: 1, num: 1, name: '김하나', email: legacy.userPrincipalName };
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [c], dir: [legacy], rosterIsNew: true }));
    expect(p.students[0].action).not.toBe('rename');
  });
  test('지난 학번이 다섯 자리 숫자가 아니면 무시', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '1011' })], dir: [a] }));
    expect(p.students[0]).toMatchObject({ action: 'rename', byName: true });
  });
  test('지난 학번 계정이 없으면 못 찾음으로 남김(이름으로 찾지 않음)', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10199' })], dir: [a] }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test('지난 계정 열이 지난 학번 열보다 먼저', () => {
    const b = acct(up(26, '10102'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101', 지난계정: b.userPrincipalName })], dir: [a, b] }));
    expect(p.students[0].userId).toBe(b.id);
  });
  test('표시 이름이 학번뿐이면 이름 비교 없이', () => {
    const n = acct(up(26, '10101'), '26_10101');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [n] })))).toEqual(['rename']);
  });
});

describe('찾기: 직접 고르기·제외 줄', () => {
  const a = acct(up(26, '10101'), '김하나');
  test('직접 고른 계정이 열보다 먼저', () => {
    const b = acct(up(26, '10202'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [a, b], manual: { '20101': b.id } }));
    expect(p.students[0].userId).toBe(b.id);
  });
  test('직접 고른 계정이 없어졌으면 다른 근거로', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [a], manual: { '20101': 'gone' } }));
    expect(p.students[0].userId).toBe(a.id);
  });
  test('하지 않음', () => expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], dir: [a], manual: { '20101': 'skip' } })))).toEqual(['unmatched']));
  test('새로 만들기로 고름', () => expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나')], dir: [a], manual: { '20101': 'new' } })))).toEqual(['create']));
  test('전출 등으로 제외한 줄은 열이 있어도 하지 않음', () => {
    const s = ny(2, 1, 1, '김하나', { 지난학번: '10101' }, undefined, 7);
    const p = buildPlan(input({ list: [s], dir: [a], excludeRows: [7] }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.students[0].why).toContain('전출');
  });
  test('제외한 줄이어도 직접 고르면 진행', () => {
    const s = ny(2, 1, 1, '김하나', {}, undefined, 7);
    expect(act(buildPlan(input({ list: [s], dir: [a], excludeRows: [7], manual: { '20101': a.id } })))).toEqual(['rename']);
  });
  test('직접 고른 계정이 선생님 계정이면 막음', () => {
    const t = acct('teacher@' + D, '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나')], dir: [t], manual: { '20101': t.id } })))).toEqual(['conflict']);
  });
});

describe('찾기: 이름으로만 찾기', () => {
  test('신입생은 새로 만들기', () => expect(act(buildPlan(input({ list: [ny(1, 1, 1, '새학생')] })))).toEqual(['create']));
  test('신입생과 같은 이름이 지난해 1학년에 있으면(유급?) 확인', () => {
    const r = acct(up(26, '10305'), '새학생');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새학생')], dir: [r] }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.students[0].candidates).toEqual([r]);
  });
  test('신입생과 같은 이름이 지난해 2학년이면 상관없이 만들기', () => {
    const r = acct(up(26, '20305'), '새학생');
    expect(act(buildPlan(input({ list: [ny(1, 1, 1, '새학생')], dir: [r] })))).toEqual(['create']);
  });
  test('2학년: 지난해 1학년 같은 이름 한 명이면 이름으로 찾음(표시)', () => {
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 4, 4, '김하나')], dir: [a] }));
    expect(p.students[0]).toMatchObject({ action: 'rename', byName: true });
    expect(planCounts(p).byName).toBe(1);
  });
  test('2학년: 같은 이름 둘이면 고르지 않음', () => {
    const a = acct(up(26, '10101'), '김하나');
    const b = acct(up(26, '10707'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 4, 4, '김하나')], dir: [a, b] }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.students[0].candidates!.length).toBe(2);
  });
  test('같은 이름 둘 중 하나가 열로 다른 학생에게 걸렸으면 남은 하나로', () => {
    const a = acct(up(26, '10101'), '김하나');
    const b = acct(up(26, '10707'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(2, 4, 4, '김하나')], dir: [a, b] }));
    expect(p.students.map((s) => s.userId)).toEqual([a.id, b.id]);
  });
  test('3학년: 지난해 2학년에서 찾음(1학년 같은 이름은 무시)', () => {
    const a = acct(up(26, '20101'), '김하나');
    const b = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(3, 2, 2, '김하나')], dir: [a, b] }));
    expect(p.students[0].userId).toBe(a.id);
  });
  test('한 학년 아래에 없고 같은 학년에만 있으면(유급) 후보로만', () => {
    const r = acct(up(26, '20101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나')], dir: [r] }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.students[0].candidates).toEqual([r]);
  });
  test('두 해 전 주소(25_) 계정은 자동으로 잡지 않음', () => {
    const old = acct(up(25, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나')], dir: [old] }));
    expect(p.students[0].action).toBe('unmatched');
  });
  test('못 찾은 2·3학년: 전입생 만들기를 켜면 새로 만들기', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '전입생')], createUnmatched: true }));
    expect(p.students[0]).toMatchObject({ action: 'create', transfer: true });
    expect(planCounts(p).transfer).toBe(1);
  });
  test('전입생 만들기를 켜도 같은 이름 후보가 있으면 만들지 않음', () => {
    const r = acct(up(26, '20101'), '전입생');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '전입생')], dir: [r], createUnmatched: true })))).toEqual(['unmatched']);
  });
  test('전입생 만들기를 끄면 못 찾음', () => expect(act(buildPlan(input({ list: [ny(3, 1, 1, '전입생')] })))).toEqual(['unmatched']));
  test('앱 명단(지난해)으로도 이름 찾기', () => {
    const legacy = acct('s9999@' + D, '김하나');
    const c: IStudent = { grade: 1, cls: 1, num: 1, name: '김하나', email: legacy.userPrincipalName };
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나')], current: [c], dir: [legacy] })))).toEqual(['conflict']); // 학생 모양 아님 → 막음
    const l2 = acct('9999@' + D, '김하나');
    const c2: IStudent = { ...c, email: l2.userPrincipalName };
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나')], current: [c2], dir: [l2] })))).toEqual(['rename']);
  });
});

describe('찾기: 겹침·꼬리 물기·막기', () => {
  test('두 학생이 한 계정에 걸리면 둘 다 확인', () => {
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(2, 2, 2, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(act(p)).toEqual(['conflict', 'conflict']);
  });
  test('학번이 겹치는 두 줄은 둘 다 확인', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '가', {}, undefined, 2), ny(1, 1, 1, '나', {}, undefined, 3)] }));
    expect(act(p)).toEqual(['conflict', 'conflict']);
  });
  test('새 주소를 이번에 안 바뀌는 다른 계정이 쓰면 확인', () => {
    const o = acct(up(27, '20101'), '다른학생');
    const a = acct(up(26, '10101'), '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a, o] })))[0]).toBe('conflict');
  });
  test('새 주소를 쓰는 계정이 이번에 비켜도 옛 주소는 별칭으로 남으니 꼬리 무는 학생은 막음', () => {
    const A = acct(up(27, '20101'), '가');
    const B = acct(up(27, '20201'), '나');
    const C = acct(up(27, '20301'), '다');
    const p = buildPlan(
      input({
        list: [ny(2, 2, 1, '가', { 지난계정: A.userPrincipalName }), ny(2, 3, 1, '나', { 지난계정: B.userPrincipalName }), ny(2, 4, 1, '다', { 지난계정: C.userPrincipalName })],
        dir: [A, B, C]
      })
    );
    expect(act(p)).toEqual(['conflict', 'conflict', 'rename']);
    expect(p.students[0].why).toContain('별칭');
  });
  test('새 주소가 다른 계정의 별칭(옛 주소)이면 막음', () => {
    const a = acct(up(26, '10101'), '김하나');
    const o = acct(up(27, '30101'), '졸업생', { proxyAddresses: [`SMTP:${up(27, '30101')}`, `smtp:${up(27, '20101')}`] });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a, o] }));
    expect(p.students[0].action).toBe('conflict');
    expect(p.students[0].why).toContain('별칭');
  });
  test('자기 계정의 별칭으로 돌아가는 것은 됨', () => {
    const a = acct(up(26, '10101'), '김하나', { proxyAddresses: [`smtp:${up(27, '20101')}`] });
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] })))).toEqual(['rename']);
  });
  test('새로 만들 주소가 다른 계정 별칭이면 만들지 않음', () => {
    const o = acct(up(27, '20101'), '이사람', { proxyAddresses: [`smtp:${up(27, '10101')}`] });
    expect(act(buildPlan(input({ list: [ny(1, 1, 1, '새')], dir: [o] })))).toEqual(['conflict']);
  });
  test('맞바꾸기(돌아 물림)는 막고, 그 주소를 쓰려던 학생도 막음', () => {
    const A = acct(up(27, '20101'), '가');
    const B = acct(up(27, '20201'), '나');
    const C = acct(up(26, '10101'), '다');
    const p = buildPlan(
      input({
        list: [ny(2, 2, 1, '가', { 지난계정: A.userPrincipalName }), ny(2, 1, 1, '나', { 지난계정: B.userPrincipalName }), ny(2, 9, 9, '다', { 지난계정: C.userPrincipalName })],
        dir: [A, B, C]
      })
    );
    expect(act(p).slice(0, 2)).toEqual(['conflict', 'conflict']);
    // 다는 다른 주소(27_20909)라 영향 없음
    expect(p.students[2].action).toBe('rename');
  });
  test('막힌 학생의 지금 주소를 새 주소로 쓰려던 학생은 같이 막음', () => {
    // 가(27_20101)는 이름이 달라 막힘 → 27_20101을 새 주소로 쓰려던 나도 막혀야 함
    const A = acct(up(27, '20101'), '가');
    const B = acct(up(26, '10101'), '나');
    const p = buildPlan(input({ list: [ny(2, 2, 1, '엉뚱', { 지난계정: A.userPrincipalName }), ny(2, 1, 1, '나', { 지난계정: B.userPrincipalName })], dir: [A, B] }));
    expect(act(p)).toEqual(['conflict', 'conflict']);
  });
  test('선생님 계정(숫자로 시작 안 함)은 이름이 같아도 안 바꿈', () => {
    const t = acct('kim@' + D, '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: t.userPrincipalName })], dir: [t] })))).toEqual(['conflict']);
  });
  test('꺼진 계정은 표시', () => {
    const a = acct(up(26, '10101'), '김하나', { accountEnabled: false });
    expect(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] })).students[0].disabled).toBe(true);
  });
  test('300명이 한꺼번에여도 계정마다 하나씩, 겹침 없음', () => {
    const list: INyStudent[] = [];
    const dir: IDirStudent[] = [];
    for (let c = 1; c <= 10; c++)
      for (let n = 1; n <= 30; n++) {
        const d = acct(up(26, sid(1, c, n)), `학생${c}-${n}`);
        dir.push(d);
        list.push(ny(2, ((c + 3) % 10) + 1, n, `학생${c}-${n}`, { 지난계정: d.userPrincipalName }));
      }
    const p = buildPlan(input({ list, dir }));
    expect(planCounts(p).rename).toBe(300);
    expect(new Set(p.students.map((s) => s.userId)).size).toBe(300);
    expect(new Set(p.students.map((s) => s.toUpn)).size).toBe(300);
  });
});

describe('찾기: 표시 이름·주소 규칙', () => {
  test('표시 이름 속 학번만 새 학번으로', () => {
    expect(renameDisplay('10101 김하나', '10101', '20305')).toBe('20305 김하나');
    expect(renameDisplay('김하나', '10101', '20305')).toBe('김하나');
    expect(renameDisplay('110101 김하나', '10101', '20305')).toBe('110101 김하나');
    expect(renameDisplay('26_10101', '10101', '20305')).toBe('26_20305');
  });
  test('주소 규칙: 소문자', () => expect(targetUpn(2027, '20101', 'DAEJIN.SEN.HS.KR')).toBe('27_20101@daejin.sen.hs.kr'));
  test('디렉터리 주소가 대문자여도 이미 새 주소면 그대로', () => {
    const d = acct('27_20101@DAEJIN.SEN.HS.KR', '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: d.userPrincipalName })], dir: [d] })))).toEqual(['keep']);
  });
  test('도메인 칸 검사', () => {
    expect(domainProblem('')).toBeDefined();
    expect(domainProblem('@daejin.sen.hs.kr')).toBeDefined();
    expect(domainProblem('daejin')).toBeDefined();
    expect(domainProblem('daejin.sen.hs.kr')).toBeUndefined();
  });
  test('학년도를 잘못 고르면 알아챔', () => {
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ year: 2028, list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(yearMismatch(p)).toEqual({ expected: '27_', seen: '26_' });
    const ok = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(yearMismatch(ok)).toBeUndefined();
  });
  test('명단이 이미 새 학년도인지: 80% 넘게 같을 때만', () => {
    const l = Array.from({ length: 10 }, (_, i) => ny(1, 1, i + 1, `학생${i}`));
    const same8 = l.slice(0, 8).map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name }));
    expect(rosterLooksNew(l, same8)).toBe(false);
    const same9 = l.slice(0, 9).map((s) => ({ grade: s.grade, cls: s.cls, num: s.num, name: s.name }));
    expect(rosterLooksNew(l, same9)).toBe(true);
  });
  test('빈 명단이면 할 일 없음', () => {
    const p = buildPlan(input({}));
    expect(p.students.length + p.groups.length + p.leaving.length).toBe(0);
  });
});

describe('졸업·전출 목록', () => {
  test('3학년(새 명단에 없음)은 졸업 목록에만, 지우지 않음', () => {
    const s3 = cur(3, 1, 1, '졸업생');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], current: [s3], dir: [acct(s3.email as string, '졸업생')] }));
    expect(p.leaving.map((x) => x.displayName)).toEqual(['졸업생']);
    expect(itemsOf(p).some((x) => x.userId === `u-${s3.email}`)).toBe(false);
  });
  test('2학년 명단을 올렸는데 지난해 1학년 학생이 없으면 전출 예상', () => {
    const s1 = cur(1, 1, 1, '떠난학생');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '다른학생')], current: [s1], dir: [acct(s1.email as string, '떠난학생')] }));
    expect(p.leaving.length).toBe(1);
  });
  test('새 명단에 걸린 계정은 졸업 목록에 없음', () => {
    const s1 = cur(1, 1, 1, '김하나');
    const d = acct(s1.email as string, '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난학번: '10101' })], current: [s1], dir: [d] }));
    expect(p.leaving.length).toBe(0);
  });
});

// ======================= 2. 반 그룹: 빠지는 학생이 없게 =======================

describe('반 그룹', () => {
  const a = acct(up(26, '10101'), '김하나');
  const t = acct('teacher@' + D, '담임');
  const g11 = grp('1학년 1반');
  const g21 = grp('2학년 1반');
  const base = (over: Partial<ISaPlanInput> = {}): ISaPlan =>
    buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(1, 1, 1, '새')],
        dir: [a],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [mem(a), mem(t)], [g21.id]: [mem(t)] },
        ...over
      })
    );
  test('재학생은 옛 반에서 빼고 새 반에 넣음, 신입생은 새 반에', () => {
    const p = base();
    const op11 = p.groups.find((g) => g.groupId === g11.id)!;
    const op21 = p.groups.find((g) => g.groupId === g21.id)!;
    expect(op11.remove.map((m) => m.userId)).toEqual([a.id]);
    expect(op11.add.map((m) => m.upn)).toEqual([up(27, '10101')]);
    expect(op21.add.map((m) => m.userId)).toEqual([a.id]);
  });
  test('선생님 회원은 절대 빼지 않음', () => {
    const p = base();
    expect(p.groups.some((g) => g.remove.some((m) => m.userId === t.id))).toBe(false);
  });
  test('이미 들어 있는 학생은 다시 넣지 않음', () => {
    const p = base({ members: { [g11.id]: [mem(t)], [g21.id]: [mem(a)] } });
    expect(p.groups.find((g) => g.groupId === g21.id)).toBeUndefined();
  });
  test('못 찾은 학생의 후보 계정은 반 그룹에서 빼지 않음', () => {
    const b = acct(up(26, '10102'), '이둘');
    const c = acct(up(26, '10103'), '이둘');
    const p = buildPlan(input({ list: [ny(2, 1, 2, '이둘')], dir: [b, c], groupOf: { '1-1': g11 }, members: { [g11.id]: [mem(b), mem(c)] } }));
    expect(p.students[0].action).toBe('unmatched');
    // 1학년이 새 명단에 없으니 1-1 그룹은 아예 안 건드림
    expect(p.groups.length).toBe(0);
  });
  test('확인 필요 학생의 지금 계정은 새 학년 그룹에서도 빼지 않음', () => {
    const b = acct(up(26, '20101'), '다른');
    const p = buildPlan(
      input({ list: [ny(2, 1, 1, '이름다름', { 지난계정: b.userPrincipalName }), ny(2, 1, 2, '새로')], dir: [b], groupOf: { '2-1': g21 }, members: { [g21.id]: [mem(b)] }, createUnmatched: true })
    );
    expect(p.students[0].action).toBe('conflict');
    const op = p.groups.find((g) => g.groupId === g21.id);
    expect(op ? op.remove.length : 0).toBe(0);
  });
  test('새 명단에 없는 학년의 그룹은 건드리지 않음', () => {
    const g31 = grp('3학년 1반');
    const s = acct(up(26, '30101'), '졸업생');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '1-1': g11, '3-1': g31 }, members: { [g31.id]: [mem(s)] } }));
    expect(p.groups.some((g) => g.groupId === g31.id)).toBe(false);
  });
  test('반이 줄면(10반 없어짐) 그 학년 10반 그룹의 학생은 뺌', () => {
    const g110 = grp('1학년 10반');
    const s = acct(up(26, '11001'), '옛십반');
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], dir: [s], groupOf: { '1-1': g11, '1-10': g110 }, members: { [g110.id]: [mem(s)] } }));
    expect(p.groups.find((g) => g.groupId === g110.id)!.remove.map((m) => m.userId)).toEqual([s.id]);
  });
  test.each([
    ['동적 그룹', { groupTypes: ['DynamicMembership'], membershipRule: 'user.department -eq "1-1"' }, '동적'],
    ['동기화 그룹', { onPremisesSyncEnabled: true }, '온프레미스'],
    ['메일 사용 보안 그룹', { mailEnabled: true, securityEnabled: true }, '메일 그룹'],
    ['배포 목록', { mailEnabled: true, securityEnabled: false }, '메일 그룹']
  ])('%s는 회원을 바꾸지 않고 알림', (_n, extra, word) => {
    const g = grp('1학년 1반', extra as Partial<ISaGroup>);
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '1-1': g }, members: { [g.id]: [] } }));
    expect(p.groups.length).toBe(0);
    expect(p.groupIssues[0].text).toContain(word as string);
  });
  test('Microsoft 365 그룹(팀)은 바꿈', () => {
    const g = grp('1학년 1반', { groupTypes: ['Unified'], mailEnabled: true });
    expect(buildPlan(input({ list: [ny(1, 1, 1, '새')], groupOf: { '1-1': g }, members: { [g.id]: [] } })).groups.length).toBe(1);
  });
  test('한 그룹을 두 반에 고르면 둘 다 막음', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '가'), ny(1, 2, 1, '나')], groupOf: { '1-1': g11, '1-2': g11 }, members: { [g11.id]: [] } }));
    expect(p.groups.length).toBe(0);
    expect(p.groupIssues.length).toBe(2);
  });
  test('그룹을 못 찾은 반은 알림만', () => {
    const p = buildPlan(input({ list: [ny(1, 3, 1, '가')] }));
    expect(p.groupIssues[0].text).toContain('찾지 못했습니다');
  });
  test('한 명 먼저: 그 학생 것만 남음(다른 학생 빼기 없음)', () => {
    const b = acct(up(26, '10102'), '나졸업');
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(1, 1, 1, '새')],
        dir: [a, b],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [mem(a), mem(b)], [g21.id]: [] }
      })
    );
    const r = restrictPlan(p, '20101');
    const all = r.groups.flatMap((g) => g.add.concat(g.remove as { userId?: string; upn: string; name: string }[]));
    expect(all.every((m) => m.userId === a.id || m.upn === up(27, '20101'))).toBe(true);
    expect(planCounts(r)).toMatchObject({ rename: 1, groupAdd: 1, groupRemove: 1, create: 0 });
  });
  test('한 명 먼저(신입생): 만들기와 그 학생 그룹 넣기만', () => {
    const r = restrictPlan(base(), '10101');
    expect(planCounts(r)).toMatchObject({ create: 1, rename: 0, groupAdd: 1, groupRemove: 0 });
  });
});

// ======================= 3. 바꾸기(가짜 Graph) =======================

interface IUser {
  userPrincipalName: string;
  displayName: string;
  manager?: { id: string; mail?: string; userPrincipalName?: string } | null;
  mail?: string;
  surname?: string;
  givenName?: string;
  jobTitle?: string;
  officeLocation?: string;
  businessPhones?: string[];
  department?: string;
  proxyAddresses?: string[];
  createdDateTime?: string;
  assignedLicenses?: { skuId: string }[];
  licenseAssignmentStates?: { skuId: string; assignedByGroup?: string }[];
  usageLocation?: string;
}
interface IFake {
  users: { [id: string]: IUser };
  members: { [gid: string]: string[] };
  calls: string[];
  /** 요청 전에 실패시키기 */
  fail?: (m: string, p: string, b?: unknown) => { status: number; message: string } | undefined;
  /** 요청은 처리하고 응답만 끊기 */
  lose?: (m: string, p: string, b?: unknown) => boolean;
  hist?: ISaHistory;
  saveFail?: number;
  saves: ISaHistory[];
  clock: { t: number };
  mailNoop?: boolean;
}
const T0 = Date.parse('2027-02-25T09:00:00Z');
function mkFake(over: Partial<IFake> = {}): IFake {
  return { users: {}, members: {}, calls: [], saves: [], clock: { t: T0 }, ...over };
}
const E = (status: number, message: string): Error => Object.assign(new Error(message), { status });
function fakeCall(f: IFake): SaCall {
  let n = 0;
  return async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
    f.calls.push(`${m} ${p}`);
    f.clock.t += 1000;
    const bad = f.fail && f.fail(m, p, b);
    if (bad) throw E(bad.status, bad.message);
    const out = handle(f, m, p, b, () => `new${++n}`);
    if (f.lose && f.lose(m, p, b)) throw E(504, 'Gateway Timeout');
    return out as T;
  };
}
function handle(f: IFake, m: string, p: string, b: unknown, newId: () => string): unknown {
  let mm: RegExpExecArray | null;
  if ((m === 'PUT' || m === 'DELETE') && (mm = /^\/users\/([^/?]+)\/manager\/\$ref$/.exec(p))) {
    const u = f.users[decodeURIComponent(mm[1])];
    if (!u) throw E(404, 'Resource does not exist');
    if (m === 'DELETE') {
      if (!u.manager) throw E(404, 'nf');
      u.manager = null;
      return undefined;
    }
    const to = decodeURIComponent(String((b as { '@odata.id': string })['@odata.id']).split('/').pop() as string);
    const t = f.users[to];
    if (!t) throw E(404, 'Resource does not exist');
    u.manager = { id: to, mail: t.mail || t.userPrincipalName, userPrincipalName: t.userPrincipalName };
    return undefined;
  }
  if (m === 'PATCH' && (mm = /^\/users\/([^/?]+)$/.exec(p))) {
    const u = f.users[mm[1]];
    if (!u) throw E(404, 'Resource does not exist');
    const body = b as { userPrincipalName?: string; mail?: string; displayName?: string; department?: string | null; passwordProfile?: unknown };
    if (body.userPrincipalName) {
      const want = body.userPrincipalName.toLowerCase();
      if (Object.keys(f.users).some((k) => k !== mm![1] && (f.users[k].userPrincipalName.toLowerCase() === want || (f.users[k].proxyAddresses || []).some((x) => x.toLowerCase() === `smtp:${want}`))))
        throw E(400, 'Another object with the same value for property userPrincipalName already exists.');
      u.proxyAddresses = (u.proxyAddresses || []).concat(`smtp:${u.userPrincipalName}`);
      u.userPrincipalName = body.userPrincipalName;
    }
    if (body.displayName) u.displayName = body.displayName;
    if ('department' in body) u.department = body.department === null ? undefined : body.department;
    if (body.mail && !f.mailNoop) u.mail = body.mail;
    if ((b as { usageLocation?: string }).usageLocation) u.usageLocation = (b as { usageLocation: string }).usageLocation;
    ['surname', 'givenName', 'jobTitle', 'officeLocation', 'businessPhones'].forEach((k) => {
      if (k in (b as object)) (u as unknown as Record<string, unknown>)[k] = (b as Record<string, unknown>)[k] === null ? undefined : (b as Record<string, unknown>)[k];
    });
    return undefined;
  }
  if (m === 'GET' && (mm = /^\/users\/([^/?]+)\?/.exec(p))) {
    const key = decodeURIComponent(mm[1]);
    const id = f.users[key] ? key : Object.keys(f.users).find((k) => f.users[k].userPrincipalName.toLowerCase() === key.toLowerCase());
    if (!id) throw E(404, 'Resource does not exist');
    return { id, ...f.users[id] };
  }
  if (m === 'POST' && p === '/users') {
    const body = b as { userPrincipalName: string; displayName: string; department?: string };
    if (Object.keys(f.users).some((k) => f.users[k].userPrincipalName.toLowerCase() === body.userPrincipalName.toLowerCase()))
      throw E(400, 'Another object with the same value for property userPrincipalName already exists.');
    const id = newId();
    f.users[id] = { userPrincipalName: body.userPrincipalName, displayName: body.displayName, department: body.department, createdDateTime: new Date(f.clock.t).toISOString() };
    return { id };
  }
  if (m === 'POST' && (mm = /^\/users\/([^/]+)\/assignLicense$/.exec(p))) {
    const u = f.users[mm[1]];
    if (!u) return undefined; // 예전 시험(계정 없이 부름)과 같게
    const body = b as { addLicenses: { skuId: string }[]; removeLicenses: string[] };
    if (body.addLicenses.length && !u.usageLocation && u.assignedLicenses) throw E(400, 'License assignment failed because service plans require usage location');
    const cur = (u.assignedLicenses || []).map((l) => l.skuId).filter((x) => body.removeLicenses.indexOf(x) < 0);
    body.addLicenses.forEach((l) => cur.indexOf(l.skuId) < 0 && cur.push(l.skuId));
    u.assignedLicenses = cur.map((skuId) => ({ skuId }));
    return undefined;
  }
  if (m === 'DELETE' && (mm = /^\/users\/([^/]+)$/.exec(p))) {
    if (!f.users[mm[1]]) throw E(404, 'nf');
    delete f.users[mm[1]];
    return undefined;
  }
  if (m === 'POST' && (mm = /^\/groups\/([^/]+)\/members\/\$ref$/.exec(p))) {
    const uid = String((b as { '@odata.id': string })['@odata.id']).split('/').pop() as string;
    if (!f.users[uid]) throw E(404, 'Resource does not exist');
    const l = (f.members[mm[1]] = f.members[mm[1]] || []);
    if (l.indexOf(uid) >= 0) throw E(400, 'One or more added object references already exist for the following modified properties');
    l.push(uid);
    return undefined;
  }
  if (m === 'DELETE' && (mm = /^\/groups\/([^/]+)\/members\/([^/]+)\/\$ref$/.exec(p))) {
    const l = f.members[mm[1]] || [];
    const i = l.indexOf(mm[2]);
    if (i < 0) throw E(404, 'nf');
    l.splice(i, 1);
    return undefined;
  }
  throw new Error(`unexpected ${m} ${p}`);
}
function depsOf(f: IFake, over: Partial<ISaDeps> = {}): ISaDeps {
  return {
    call: fakeCall(f),
    loadHistory: async () => (f.hist ? JSON.parse(JSON.stringify(f.hist)) : undefined),
    saveHistory: async (h) => {
      if (f.saveFail && f.saveFail-- > 0) throw new Error('save');
      f.hist = JSON.parse(JSON.stringify(h));
      f.saves.push(f.hist as ISaHistory);
    },
    me: { mail: 'admin@d', name: '관리' },
    test: false,
    now: () => f.clock.t,
    waitMs: [0, 0, 0],
    ...over
  };
}
const writes = (f: IFake): string[] => f.calls.filter((c) => !/^GET /.test(c));
const PW = 'Daejin2027!';

/** 재학생 둘(김하나 1-1→2-1, 이둘 1-2→2-2) + 신입생 하나(1-1) + 선생님 회원 */
function world(): { f: IFake; plan: ISaPlan; ids: { a: string; b: string }; g: { [k: string]: ISaGroup } } {
  const a = acct(up(26, '10101'), '10101 김하나', { department: '1학년 1반' });
  const b = acct(up(26, '10201'), '10201 이둘');
  const g = { g11: grp('1학년 1반'), g12: grp('1학년 2반'), g21: grp('2학년 1반'), g22: grp('2학년 2반') };
  const f = mkFake({
    users: {
      [a.id]: { userPrincipalName: a.userPrincipalName, displayName: a.displayName, department: '1학년 1반', createdDateTime: '2026-03-01T00:00:00Z' },
      [b.id]: { userPrincipalName: b.userPrincipalName, displayName: b.displayName, createdDateTime: '2026-03-01T00:00:00Z' },
      t1: { userPrincipalName: 'teacher@' + D, displayName: '담임' }
    },
    members: { [g.g11.id]: [a.id, 't1'], [g.g12.id]: [b.id], [g.g21.id]: ['t1'], [g.g22.id]: [] }
  });
  const plan = buildPlan(
    input({
      nameFormat: 'idName',
      list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(2, 2, 1, '이둘', { 지난계정: b.userPrincipalName }), ny(1, 1, 1, '새학생')],
      dir: [a, b],
      groupOf: { '1-1': g.g11, '1-2': g.g12, '2-1': g.g21, '2-2': g.g22 },
      members: {
        [g.g11.id]: [mem(a), { id: 't1', userPrincipalName: 'teacher@' + D }],
        [g.g12.id]: [mem(b)],
        [g.g21.id]: [{ id: 't1', userPrincipalName: 'teacher@' + D }],
        [g.g22.id]: []
      }
    })
  );
  return { f, plan, ids: { a: a.id, b: b.id }, g };
}

describe('바꾸기: 정상', () => {
  test('주소·표시 이름·부서·메일·그룹·새 계정이 모두 바뀜', async () => {
    const { f, plan, ids, g } = world();
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true, skuId: 'sku' });
    expect(r.status).toBe('done');
    expect(f.users[ids.a]).toMatchObject({ userPrincipalName: up(27, '20101'), displayName: '20101 김하나', department: '2학년 1반', mail: up(27, '20101') });
    expect(f.users[ids.a].proxyAddresses).toContain(`smtp:${up(26, '10101')}`);
    expect(f.members[g.g21.id].sort()).toEqual([ids.a, 't1'].sort());
    expect(f.members[g.g11.id]).toContain('t1');
    expect(f.members[g.g11.id]).not.toContain(ids.a);
    const created = Object.keys(f.users).find((k) => f.users[k].userPrincipalName === up(27, '10101'))!;
    expect(f.members[g.g11.id]).toContain(created);
    expect(f.members[g.g12.id]).toEqual([]);
    expect(f.members[g.g22.id]).toEqual([ids.b]);
  });
  test('기록에 바꾸기 전 값이 있고 비밀번호는 어디에도 없음', async () => {
    const { f, plan } = world();
    await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(JSON.stringify(f.saves)).not.toContain(PW);
    const it = f.hist!.runs[0].items.find((x) => x.kind === 'rename')!;
    expect(it.before).toMatchObject({ upn: up(26, '10101'), displayName: '10101 김하나', department: '1학년 1반' });
  });
  test('첫 저장(진행 중)은 아무것도 바꾸기 전에', async () => {
    const { f, plan } = world();
    let writesAtFirstSave = -1;
    const d = depsOf(f);
    const save = d.saveHistory;
    d.saveHistory = async (h) => {
      if (writesAtFirstSave < 0) writesAtFirstSave = writes(f).length;
      await save(h);
    };
    await applySaPlan(d, plan, { password: PW, resetPassword: true });
    expect(writesAtFirstSave).toBe(0);
    expect(f.saves[0].runs[0].status).toBe('running');
  });
  test('초기화를 끄면 재학생 비밀번호 요청 없음, 신입생은 대표 비밀번호로', async () => {
    const { f, plan } = world();
    const bodies: string[] = [];
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (m !== 'GET') bodies.push(`${m} ${p} ${JSON.stringify(b)}`);
      return c<T>(m, p, b);
    };
    await applySaPlan(d, plan, { password: PW, resetPassword: false });
    expect(bodies.filter((x) => x.indexOf('passwordProfile') >= 0).map((x) => x.split(' ')[1])).toEqual(['/users']);
  });
  test('초기화를 켜면 재학생마다 첫 로그인 변경 비밀번호', async () => {
    const { f, plan } = world();
    const pw: string[] = [];
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      const s = JSON.stringify(b || {});
      if (m === 'PATCH' && s.indexOf('passwordProfile') >= 0) {
        expect(s).toContain('"forceChangePasswordNextSignIn":true');
        pw.push(p);
      }
      return c<T>(m, p, b);
    };
    await applySaPlan(d, plan, { password: PW, resetPassword: true });
    expect(pw.length).toBe(2);
  });
  test('바뀌지 않는 표시 이름·부서는 보내지 않음', async () => {
    const a = acct(up(26, '10101'), '김하나', { department: '2학년 1반' });
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: '김하나', department: '2학년 1반' } } });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    const bodies: unknown[] = [];
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (m === 'PATCH') bodies.push(b);
      return c<T>(m, p, b);
    };
    await applySaPlan(d, plan, { resetPassword: false });
    expect(bodies[0]).toEqual({ userPrincipalName: up(27, '20101') });
  });
  test('비밀번호가 필요 없는 실행(주소만, 초기화 끔)은 비밀번호 없이 됨', async () => {
    const a = acct(up(26, '10101'), '김하나');
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: '김하나' } } });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a] }));
    expect(needsPassword(plan, false)).toBe(false);
    expect(needsPassword(plan, true)).toBe(true);
    expect((await applySaPlan(depsOf(f), plan, { resetPassword: false })).status).toBe('done');
  });
  test('진행 숫자가 전체 항목 수까지', async () => {
    const { f, plan } = world();
    const seen: number[] = [];
    let total = 0;
    await applySaPlan(depsOf(f, { onProgress: (d, t) => { seen.push(d); total = t; } }), plan, { password: PW, resetPassword: true });
    expect(seen[seen.length - 1]).toBe(total);
    expect(total).toBe(itemsOf(plan).length);
  });
  test('한 명 먼저 기록은 trial로', async () => {
    const { f, plan } = world();
    const r = await applySaPlan(depsOf(f), restrictPlan(plan, '20101'), { password: PW, resetPassword: true }, true);
    expect(r.trial).toBe(true);
    expect(writes(f).every((c) => c.indexOf('/users/u-') >= 0 || /groups\/g-(1학년 1반|2학년 1반)/.test(c))).toBe(true);
  });
});

describe('바꾸기: 엉뚱한 계정 막기(실행 때 다시 확인)', () => {
  test('미리 보기 뒤 다른 사람이 주소를 바꾼 계정은 건드리지 않음', async () => {
    const { f, plan, ids } = world();
    f.users[ids.a].userPrincipalName = 'changed@' + D;
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    const it = r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!;
    expect(it.status).toBe('failed');
    expect(it.error).toContain('미리 보기');
    expect(f.calls.some((c) => c === `PATCH /users/${ids.a}`)).toBe(false);
    expect(f.users[ids.a].userPrincipalName).toBe('changed@' + D);
  });
  test('이미 새 주소인 계정은 건너뜀(비밀번호도 다시 안 바꿈)', async () => {
    const { f, plan, ids } = world();
    f.users[ids.a].userPrincipalName = up(27, '20101');
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.status).toBe('skipped');
    expect(f.calls.some((c) => c === `PATCH /users/${ids.a}`)).toBe(false);
  });
  test('미리 보기 뒤 지워진 계정은 실패로', async () => {
    const { f, plan, ids } = world();
    delete f.users[ids.a];
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.status).toBe('failed');
    expect(r.status).toBe('failed');
  });
  test('새 주소를 그사이 다른 계정이 차지하면 실패(덮어쓰지 않음)', async () => {
    const { f, plan, ids } = world();
    f.users.x = { userPrincipalName: up(27, '20101'), displayName: '끼어든계정' };
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    const it = r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!;
    expect(it.status).toBe('failed');
    expect(it.error).toContain('다른 계정');
    expect(f.users.x.displayName).toBe('끼어든계정');
  });
  test('새 계정 주소를 그사이 누가 만들면 실패(남의 계정을 이어받지 않음)', async () => {
    const { f, plan } = world();
    f.users.x = { userPrincipalName: up(27, '10101'), displayName: '남', createdDateTime: new Date(T0).toISOString() };
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    const it = r.items.find((x) => x.kind === 'create')!;
    expect(it.status).toBe('failed');
    expect(it.adopted).toBeUndefined();
    // 그 계정을 반 그룹에 넣지도 않음
    expect(Object.keys(f.members).some((k) => f.members[k].indexOf('x') >= 0)).toBe(false);
  });
  test('비밀번호 초기화를 막는 계정(관리자 등)은 주소는 바꾸고 알림', async () => {
    const { f, plan, ids } = world();
    f.fail = (m, p, b) => (m === 'PATCH' && JSON.stringify(b).indexOf('passwordProfile') >= 0 && p.indexOf(ids.a) >= 0 ? { status: 403, message: 'Insufficient privileges' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    const it = r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!;
    expect(it.status).toBe('done');
    expect(it.warn).toBe(true);
    expect(it.note).toContain('비밀번호 초기화 실패');
  });
  test('대표 비밀번호가 규칙에 안 맞으면 계정을 만들지 않고 이유', async () => {
    const { f, plan } = world();
    f.fail = (m, p) => (m === 'POST' && p === '/users' ? { status: 400, message: 'The specified password does not comply with password complexity requirements.' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: 'weakweak', resetPassword: false });
    expect(r.items.find((x) => x.kind === 'create')!.error).toContain('비밀번호 규칙');
  });
});

describe('바꾸기: 응답 끊김·재시도', () => {
  test('주소 바꾸기 응답만 끊긴 경우 다시 읽어 된 것으로', async () => {
    const { f, plan, ids } = world();
    f.lose = (m, p, b) => m === 'PATCH' && p === `/users/${ids.a}` && !!(b as { userPrincipalName?: string }).userPrincipalName;
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.status).toBe('done');
  });
  test('주소 바꾸기가 서버 오류로 실제 안 됐으면 실패', async () => {
    const { f, plan, ids } = world();
    f.fail = (m, p, b) => (m === 'PATCH' && p === `/users/${ids.a}` && (b as { userPrincipalName?: string }).userPrincipalName ? { status: 503, message: 'busy' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    const it = r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!;
    expect(it.status).toBe('failed');
    expect(it.error).toContain('바빠');
  });
  test('권한 오류(403)는 다시 읽지 않고 실패', async () => {
    const { f, plan, ids } = world();
    f.fail = (m, p, b) => (m === 'PATCH' && (b as { userPrincipalName?: string }).userPrincipalName ? { status: 403, message: 'Insufficient privileges' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.error).toContain('권한');
  });
  test('만들기 응답이 끊겼지만 만들어졌으면 이어받음(그룹·라이선스도 진행)', async () => {
    const { f, plan, g } = world();
    f.lose = (m, p) => m === 'POST' && p === '/users';
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true, skuId: 's' });
    const it = r.items.find((x) => x.kind === 'create')!;
    expect(it.status).toBe('done');
    expect(it.note).toContain('이어서');
    expect(f.members[g.g11.id]).toContain(it.userId);
    expect(f.calls.some((c) => c === `POST /users/${it.userId}/assignLicense`)).toBe(true);
  });
  test('만들기 응답이 끊기고 계정도 없으면 실패, 그룹 넣기는 건너뜀', async () => {
    const { f, plan, g } = world();
    f.fail = (m, p) => (m === 'POST' && p === '/users' ? { status: 0, message: 'Failed to fetch' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: true });
    expect(r.items.find((x) => x.kind === 'create')!.error).toContain('인터넷');
    const add = r.items.find((x) => x.kind === 'groupAdd' && x.groupId === g.g11.id)!;
    expect(add.status).toBe('skipped');
  });
  test('막 만든 계정이 아직 안 퍼져 라이선스 404면 기다렸다 다시', async () => {
    const { f, plan } = world();
    let n = 0;
    f.fail = (m, p) => (/assignLicense/.test(p) && n++ < 2 ? { status: 404, message: 'Resource does not exist' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, skuId: 's' });
    expect(r.items.find((x) => x.kind === 'create')!.warn).toBeUndefined();
    expect(f.calls.filter((c) => /assignLicense/.test(c)).length).toBe(3);
  });
  test('라이선스가 계속 안 되면 몇 번만 하고 알림', async () => {
    const { f, plan } = world();
    f.fail = (m, p) => (/assignLicense/.test(p) ? { status: 404, message: 'Resource does not exist' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, skuId: 's' });
    expect(f.calls.filter((c) => /assignLicense/.test(c)).length).toBe(4);
    expect(r.items.find((x) => x.kind === 'create')!.warn).toBe(true);
  });
  test('라이선스 수량 부족은 다시 하지 않고 알림', async () => {
    const { f, plan } = world();
    f.fail = (m, p) => (/assignLicense/.test(p) ? { status: 400, message: 'Subscription quota exceeded' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, skuId: 's' });
    expect(f.calls.filter((c) => /assignLicense/.test(c)).length).toBe(1);
    expect(r.items.find((x) => x.kind === 'create')!.note).toContain('라이선스');
    expect(r.status).toBe('done');
  });
  test('막 만든 계정이 그룹에 바로 안 들어가면 기다렸다 다시', async () => {
    const { f, plan, g } = world();
    let n = 0;
    f.fail = (m, p) => (m === 'POST' && p === `/groups/${g.g11.id}/members/$ref` && n++ < 2 ? { status: 404, message: 'Resource does not exist' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'groupAdd' && x.groupId === g.g11.id)!.status).toBe('done');
  });
  test('그룹 넣기가 권한으로 막히면 실패로 남기고 전체 실패', async () => {
    const { f, plan, g } = world();
    f.fail = (m, p) => (m === 'POST' && p === `/groups/${g.g21.id}/members/$ref` ? { status: 403, message: 'Authorization_RequestDenied' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r.status).toBe('failed');
    expect(r.items.find((x) => x.kind === 'groupAdd' && x.groupId === g.g21.id)!.status).toBe('failed');
  });
  test('재학생 그룹 넣기는 다시 하지 않음(이미 있는 계정)', async () => {
    const { f, plan, g } = world();
    f.fail = (m, p) => (m === 'POST' && p === `/groups/${g.g21.id}/members/$ref` ? { status: 404, message: 'nf' } : undefined);
    await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(f.calls.filter((c) => c === `POST /groups/${g.g21.id}/members/$ref`).length).toBe(1);
  });
  test('메일 주소가 바로 안 바뀌어도 실패 아님(참고만)', async () => {
    const { f, plan, ids } = world();
    f.fail = (m, p, b) => (m === 'PATCH' && (b as { mail?: string }).mail ? { status: 400, message: 'mail' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r.status).toBe('done');
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.note).toContain('메일 기본 주소');
  });
  test('다시 읽어 확인이 실패해도 결과는 그대로', async () => {
    const { f, plan } = world();
    f.fail = (m, p) => (m === 'GET' && /proxyAddresses/.test(p) ? { status: 503, message: 'x' } : undefined);
    expect((await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false })).status).toBe('done');
  });
});

describe('바꾸기: 동시에·잠금·기록 저장', () => {
  const running = (by: string, minsAgo: number, extra: Partial<ISaRun> = {}): ISaRun => ({
    at: new Date(T0 - minsAgo * 60000).toISOString(),
    by,
    year: 2027,
    resetPassword: false,
    status: 'running',
    items: [],
    ...extra
  });
  test('다른 관리자가 진행 중이면 시작하지 않음(아무것도 안 바꿈)', async () => {
    const { f, plan } = world();
    f.hist = { runs: [running('other@d', 5)] };
    const e = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false }).catch((x) => x);
    expect(e).toBeInstanceOf(SaBusyError);
    expect((e as SaBusyError).mine).toBe(false);
    expect(f.calls.length).toBe(0);
  });
  test('다른 관리자가 진행 중이면 계속하기(force)로도 시작 못 함', async () => {
    const { f, plan } = world();
    f.hist = { runs: [running('other@d', 5)] };
    await expect(applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, force: true })).rejects.toBeInstanceOf(SaBusyError);
  });
  test('내가 다른 창에서 시작한 것이면 한 번 묻고(force) 진행', async () => {
    const { f, plan } = world();
    f.hist = { runs: [running('ADMIN@d', 5)] };
    const e = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false }).catch((x) => x);
    expect((e as SaBusyError).mine).toBe(true);
    expect((await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, force: true })).status).toBe('done');
  });
  test('마지막 기록에서 30분 지난 진행 중 기록은 막지 않음', async () => {
    const { f, plan } = world();
    f.hist = { runs: [running('other@d', 31)] };
    expect((await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false })).status).toBe('done');
  });
  test('오래전에 시작했어도 최근에 기록을 저장했으면 진행 중', () => {
    const r = running('other@d', 120, { updatedAt: new Date(T0 - 60000).toISOString() });
    expect(runningNow({ runs: [r] }, T0)).toBeDefined();
    expect(othersRunning({ runs: [r] }, 'admin@d', T0)).toBeDefined();
    expect(othersRunning({ runs: [r] }, 'other@d', T0)).toBeUndefined();
  });
  test('다른 관리자가 되돌리는 중이면 바꾸기 시작 못 함', async () => {
    const { f, plan } = world();
    f.hist = { runs: [running('other@d', 5, { status: 'done', rollbackStartedAt: new Date(T0 - 60000).toISOString(), updatedAt: new Date(T0 - 60000).toISOString() })] };
    await expect(applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false })).rejects.toBeInstanceOf(SaBusyError);
  });
  test('대표 비밀번호 없이 만들기가 있으면 시작 안 함', async () => {
    const { f, plan } = world();
    await expect(applySaPlan(depsOf(f), plan, { resetPassword: false })).rejects.toThrow('대표 비밀번호');
    expect(f.calls.length + f.saves.length).toBe(0);
  });
  test('처음 기록 저장이 안 되면 아무것도 바꾸지 않음', async () => {
    const { f, plan } = world();
    f.saveFail = 1;
    await expect(applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false })).rejects.toThrow();
    expect(writes(f).length).toBe(0);
  });
  test('중간 저장이 실패해도 계속하고 마지막에 저장', async () => {
    const { f, plan } = world();
    let first = true;
    const d = depsOf(f);
    const save = d.saveHistory;
    let fails = 0;
    d.saveHistory = async (h) => {
      if (!first && fails < 3) {
        fails++;
        throw new Error('save');
      }
      first = false;
      await save(h);
    };
    const r = await applySaPlan(d, plan, { password: PW, resetPassword: false });
    expect(r.status).toBe('done');
    expect(f.hist!.runs[0].status).toBe('done');
  });
  test('저장할 때 그사이 생긴 다른 기록을 지우지 않음', async () => {
    const { f, plan } = world();
    const d = depsOf(f);
    const save = d.saveHistory;
    let n = 0;
    d.saveHistory = async (h) => {
      await save(h);
      if (n++ === 0) f.hist = { runs: f.hist!.runs.concat({ at: '2027-02-25T08:00:00.000Z', by: 'other@d', year: 2027, resetPassword: false, status: 'done', items: [] }) };
    };
    await applySaPlan(d, plan, { password: PW, resetPassword: false });
    expect(f.hist!.runs.some((r) => r.by === 'other@d')).toBe(true);
  });
  test('기록 보관: 실제 10개·시험 5개', () => {
    let h: ISaHistory | undefined;
    for (let i = 0; i < 14; i++) h = pushRun(h, { at: `2027-01-${pad(i + 1)}T00:00:00Z`, by: 'a', year: 2027, resetPassword: false, status: 'done', items: [] });
    for (let i = 0; i < 8; i++) h = pushRun(h, { at: `2027-02-${pad(i + 1)}T00:00:00Z`, by: 'a', year: 2027, resetPassword: false, status: 'done', items: [], test: true });
    expect(h!.runs.filter((r) => !r.test).length).toBe(10);
    expect(h!.runs.filter((r) => r.test).length).toBe(5);
    expect(h!.runs[0].at).toBe('2027-02-08T00:00:00Z');
  });
  test('테스트 주소에서는 읽기만, 바꾸는 요청 없음', async () => {
    const { f, plan } = world();
    const r = await applySaPlan(depsOf(f, { test: true }), plan, { password: PW, resetPassword: true, skuId: 's' });
    expect(writes(f)).toEqual([]);
    expect(r.items.every((x) => x.status === 'simulated')).toBe(true);
    expect(r.test).toBe(true);
    expect(rollbackTargetRun(f.hist, T0 + SA_LOCK_MS * 2)).toBeUndefined();
  });
});

describe('바꾸기: 중간에 끊긴 뒤 이어서', () => {
  test('주소 하나 바꾼 뒤 끊김 → 미리 보기를 다시 만들면 그 학생은 그대로, 나머지만', async () => {
    const { f, plan, ids, g } = world();
    // 첫 학생 주소를 바꾼 직후 창이 닫힌 것처럼: 다음 요청부터 모두 끊김
    let cut = false;
    f.fail = (m, p, b) => {
      if (cut) return { status: 0, message: 'Failed to fetch' };
      if (m === 'PATCH' && p === `/users/${ids.a}` && (b as { userPrincipalName?: string }).userPrincipalName) {
        handle(f, m, p, b, () => 'x');
        cut = true;
        return { status: 0, message: 'Failed to fetch' };
      }
      return undefined;
    };
    const r1 = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r1.status).toBe('failed');
    Object.assign(f, { fail: undefined });
    // 다시 읽은 디렉터리로 미리 보기
    const dir = Object.keys(f.users)
      .filter((k) => /^\d/.test(f.users[k].userPrincipalName))
      .map((k) => ({ id: k, ...f.users[k] }));
    const membersNow: { [k: string]: { id: string; userPrincipalName: string }[] } = {};
    Object.keys(f.members).forEach((k) => (membersNow[k] = f.members[k].map((id) => ({ id, userPrincipalName: (f.users[id] || { userPrincipalName: '' }).userPrincipalName }))));
    const plan2 = buildPlan(
      input({
        nameFormat: 'idName',
        list: [ny(2, 1, 1, '김하나', { 지난계정: up(26, '10101') }), ny(2, 2, 1, '이둘', { 지난계정: up(26, '10201') }), ny(1, 1, 1, '새학생')],
        dir,
        groupOf: { '1-1': g.g11, '1-2': g.g12, '2-1': g.g21, '2-2': g.g22 },
        members: membersNow
      })
    );
    // 김하나: 지난 계정 주소는 이제 별칭이라 못 찾지만 새 주소 계정이 같은 이름이라 '그대로'
    expect(plan2.students[0].action).toBe('keep');
    expect(plan2.students[1].action).toBe('rename');
    const r2 = await applySaPlan(depsOf(f), plan2, { password: PW, resetPassword: false, force: true });
    expect(r2.status).toBe('done');
    expect(f.members[g.g21.id]).toContain(ids.a);
    expect(f.members[g.g11.id]).not.toContain(ids.a);
    // 새 계정은 하나만
    expect(Object.keys(f.users).filter((k) => f.users[k].userPrincipalName === up(27, '10101')).length).toBe(1);
  });
  test('끊긴 기록은 30분 뒤 되돌리기 대상(진행 중 항목도 실제 상태 보고)', async () => {
    const { f, plan, ids } = world();
    let cut = false;
    f.fail = (m, p, b) => {
      if (cut) return { status: 0, message: 'Failed to fetch' };
      if (m === 'PATCH' && p === `/users/${ids.a}` && (b as { userPrincipalName?: string }).userPrincipalName) {
        handle(f, m, p, b, () => 'x');
        cut = true;
      }
      return undefined;
    };
    // 저장도 첫 번째만 되고 이후 끊김(브라우저 닫힘)
    f.saveFail = 0;
    const d = depsOf(f);
    const save = d.saveHistory;
    let n = 0;
    d.saveHistory = async (h) => {
      if (n++ === 0) await save(h);
    };
    await applySaPlan(d, plan, { password: PW, resetPassword: false });
    expect(f.hist!.runs[0].status).toBe('running');
    Object.assign(f, { fail: undefined });
    expect(rollbackTargetRun(f.hist, f.clock.t)).toBeUndefined();
    f.clock.t += SA_LOCK_MS + 1000;
    const target = rollbackTargetRun(f.hist, f.clock.t)!;
    expect(target).toBeDefined();
    const r = await rollbackSaRun(depsOf(f), target.at, { deleteCreated: true });
    expect(f.users[ids.a].userPrincipalName).toBe(up(26, '10101'));
    expect(f.users[ids.b].userPrincipalName).toBe(up(26, '10201'));
    expect(r.rolledBackAt).toBeDefined();
  });
});

// ======================= 4. 되돌리기 =======================

describe('되돌리기', () => {
  const run = async (opts: { reset?: boolean } = {}): Promise<{ f: IFake; at: string; ids: { a: string; b: string }; g: { [k: string]: ISaGroup }; created: string }> => {
    const w = world();
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: !!opts.reset, skuId: 's' });
    const created = r.items.find((x) => x.kind === 'create')!.userId as string;
    return { f: w.f, at: r.at, ids: w.ids, g: w.g, created };
  };
  test('모두 처음 상태로(주소·표시 이름·부서·메일·그룹·만든 계정)', async () => {
    const { f, at, ids, g, created } = await run();
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(f.users[ids.a]).toMatchObject({ userPrincipalName: up(26, '10101'), displayName: '10101 김하나', department: '1학년 1반' });
    expect(f.users[ids.b].department).toBeUndefined();
    expect(f.users[created]).toBeUndefined();
    expect(f.members[g.g11.id].sort()).toEqual([ids.a, 't1'].sort());
    expect(f.members[g.g12.id]).toEqual([ids.b]);
    expect(f.members[g.g21.id]).toEqual(['t1']);
    expect(f.members[g.g22.id]).toEqual([]);
    expect(r.rolledBackAt).toBeDefined();
    expect(r.rollbackStartedAt).toBeUndefined();
  });
  test('만든 계정 지우기를 끄면 계정은 남김', async () => {
    const { f, at, created } = await run();
    await rollbackSaRun(depsOf(f), at, { deleteCreated: false });
    expect(f.users[created]).toBeDefined();
  });
  test('이어받은 계정(이번에 만든 게 아님)은 지우지 않음', async () => {
    const w = world();
    w.f.lose = (m, p) => m === 'POST' && p === '/users';
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    Object.assign(w.f, { lose: undefined });
    const it = r.items.find((x) => x.kind === 'create')!;
    Object.assign(it, { adopted: true });
    w.f.hist!.runs[0].items.find((x) => x.kind === 'create')!.adopted = true;
    await rollbackSaRun(depsOf(w.f), r.at, { deleteCreated: true });
    expect(w.f.users[it.userId as string]).toBeDefined();
  });
  test('원래 들어 있던 그룹(건너뜀)은 되돌릴 때 빼지 않음', async () => {
    const w = world();
    // 미리 보기 뒤 누가 김하나를 2학년 1반에 미리 넣어 둠
    w.f.members[w.g.g21.id].push(w.ids.a);
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'groupAdd' && x.groupId === w.g.g21.id)!.status).toBe('skipped');
    await rollbackSaRun(depsOf(w.f), r.at, { deleteCreated: true });
    expect(w.f.members[w.g.g21.id]).toContain(w.ids.a);
  });
  test('빼기가 404(이미 빠짐·응답 끊김 뒤 다시 보냄)여도 되돌리면 미리 보기 때처럼 다시 넣음', async () => {
    const w = world();
    w.f.members[w.g.g12.id] = [];
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'groupRemove' && x.groupId === w.g.g12.id)!.status).toBe('done');
    await rollbackSaRun(depsOf(w.f), r.at, { deleteCreated: true });
    expect(w.f.members[w.g.g12.id]).toEqual([w.ids.b]);
  });
  test('그사이 주소가 또 바뀐 계정은 건너뛰고, 고친 뒤 다시 되돌리면 됨', async () => {
    const { f, at, ids } = await run();
    f.users[ids.a].userPrincipalName = 'manual@' + D;
    const r1 = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r1.rolledBackAt).toBeUndefined();
    expect(f.users[ids.a].userPrincipalName).toBe('manual@' + D);
    // 실패한 것은 원래 상태(done)로 돌아가 다시 할 수 있음
    expect(f.hist!.runs[0].items.find((x) => x.userId === ids.a && x.kind === 'rename')!.status).toBe('done');
    expect(rollbackTargetRun(f.hist, f.clock.t)!.at).toBe(at);
    f.users[ids.a].userPrincipalName = up(27, '20101');
    const r2 = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r2.rolledBackAt).toBeDefined();
    expect(f.users[ids.a].userPrincipalName).toBe(up(26, '10101'));
  });
  test('되돌리기가 서버 오류로 일부 실패하면 그 항목만 다시', async () => {
    const { f, at, ids, g } = await run();
    f.fail = (m, p) => (m === 'DELETE' && p === `/groups/${g.g21.id}/members/${ids.a}/$ref` ? { status: 503, message: 'busy' } : undefined);
    const r1 = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r1.rolledBackAt).toBeUndefined();
    Object.assign(f, { fail: undefined });
    const calls0 = f.calls.length;
    const r2 = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r2.rolledBackAt).toBeDefined();
    // 두 번째에는 남은 것만
    expect(f.calls.slice(calls0).filter((c) => !/^GET/.test(c))).toEqual([`DELETE /groups/${g.g21.id}/members/${ids.a}/$ref`]);
    expect(f.members[g.g21.id]).toEqual(['t1']);
  });
  test('그사이 표시 이름·부서를 고쳤으면 그 값은 그대로', async () => {
    const { f, at, ids } = await run();
    f.users[ids.a].displayName = '김하나(반장)';
    f.users[ids.a].department = '학생회';
    await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(f.users[ids.a]).toMatchObject({ userPrincipalName: up(26, '10101'), displayName: '김하나(반장)', department: '학생회' });
  });
  test('옛 주소를 그사이 다른 계정이 쓰면 되돌리기 실패로 알림(덮어쓰지 않음)', async () => {
    const { f, at, ids } = await run();
    f.users.x = { userPrincipalName: up(26, '10101'), displayName: '다른' };
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r.rolledBackAt).toBeUndefined();
    expect(r.items.find((x) => x.userId === ids.a && x.kind === 'rename')!.error).toContain('다른 계정');
    expect(f.users.x.userPrincipalName).toBe(up(26, '10101'));
  });
  test('이미 지워진 만든 계정·이미 빠진 회원은 되돌린 것으로', async () => {
    const { f, at, created, g } = await run();
    delete f.users[created];
    f.members[g.g11.id] = f.members[g.g11.id].filter((x) => x !== created);
    expect((await rollbackSaRun(depsOf(f), at, { deleteCreated: true })).rolledBackAt).toBeDefined();
  });
  test('메일 주소 되돌리기가 안 돼도 주소는 되돌림', async () => {
    const { f, at, ids } = await run();
    f.fail = (m, p, b) => (m === 'PATCH' && (b as { mail?: string }).mail ? { status: 400, message: 'x' } : undefined);
    const r = await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(r.rolledBackAt).toBeDefined();
    expect(f.users[ids.a].userPrincipalName).toBe(up(26, '10101'));
  });
  test('되돌리면 옛 주소(자기 별칭)로 돌아가고 새 주소는 별칭으로 남음', async () => {
    const { f, at, ids } = await run();
    await rollbackSaRun(depsOf(f), at, { deleteCreated: true });
    expect(f.users[ids.a].userPrincipalName).toBe(up(26, '10101'));
    expect(f.users[ids.a].proxyAddresses).toContain(`smtp:${up(27, '20101')}`);
  });
  test('진행 중(30분 안)인 실행은 되돌리지 않음', async () => {
    const f = mkFake();
    const r: ISaRun = { at: new Date(T0 - 60000).toISOString(), by: 'admin@d', year: 2027, resetPassword: false, status: 'running', items: [{ kind: 'rename', label: 'x', userId: 'u', status: 'done' }] };
    f.hist = { runs: [r] };
    await expect(rollbackSaRun(depsOf(f), r.at, { deleteCreated: true })).rejects.toBeInstanceOf(SaBusyError);
    expect(rollbackTargetRun(f.hist, T0)).toBeUndefined();
  });
  test('다른 실행이 진행 중이면 되돌리지 않음', async () => {
    const { f, at } = await run();
    f.hist!.runs.push({ at: new Date(f.clock.t - 1000).toISOString(), by: 'other@d', year: 2027, resetPassword: false, status: 'running', items: [] });
    await expect(rollbackSaRun(depsOf(f), at, { deleteCreated: true })).rejects.toBeInstanceOf(SaBusyError);
  });
  test('되돌리는 동안 표시가 남아 다른 창이 바꾸기를 못 함', async () => {
    const { f, at } = await run();
    let seen: ISaRun | undefined;
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      if (!seen && m !== 'GET') seen = runningNow(f.hist, f.clock.t, 'none');
      return c<T>(m, p, b);
    };
    await rollbackSaRun(d, at, { deleteCreated: true });
    expect(seen).toBeDefined();
    expect(runningNow(f.hist, f.clock.t)).toBeUndefined();
  });
  test('끊긴 실행의 만들기(하는 중): 실행 뒤 만들어진 계정만 지움', async () => {
    const f = mkFake({
      users: {
        mine: { userPrincipalName: up(27, '10101'), displayName: '새', createdDateTime: new Date(T0 + 5000).toISOString() },
        old: { userPrincipalName: up(27, '10102'), displayName: '옛', createdDateTime: new Date(T0 - 86400000).toISOString() }
      }
    });
    const r: ISaRun = {
      at: new Date(T0).toISOString(),
      by: 'admin@d',
      year: 2027,
      resetPassword: false,
      status: 'running',
      items: [
        { kind: 'create', label: '10101 새', after: { upn: up(27, '10101') }, status: 'todo' },
        { kind: 'create', label: '10102 옛', after: { upn: up(27, '10102') }, status: 'todo' }
      ]
    };
    f.hist = { runs: [r] };
    f.clock.t = T0 + SA_LOCK_MS + 60000;
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.users.mine).toBeUndefined();
    expect(f.users.old).toBeDefined();
  });
  test('실패로 기록된 만들기도 실제로 만들어졌으면 지움', async () => {
    const f = mkFake({ users: { made: { userPrincipalName: up(27, '10101'), displayName: '새', createdDateTime: new Date(T0 + 5000).toISOString() } } });
    const r: ISaRun = { at: new Date(T0).toISOString(), by: 'admin@d', year: 2027, resetPassword: false, status: 'failed', items: [{ kind: 'create', label: '10101 새', after: { upn: up(27, '10101') }, status: 'failed' }] };
    f.hist = { runs: [r] };
    f.clock.t = T0 + 60000;
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.users.made).toBeUndefined();
  });
  test('만든 때를 모르는 계정은 지우지 않음', async () => {
    const f = mkFake({ users: { made: { userPrincipalName: up(27, '10101'), displayName: '새' } } });
    const r: ISaRun = { at: new Date(T0).toISOString(), by: 'admin@d', year: 2027, resetPassword: false, status: 'failed', items: [{ kind: 'create', label: '10101 새', after: { upn: up(27, '10101') }, status: 'failed' }] };
    f.hist = { runs: [r] };
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.users.made).toBeDefined();
  });
  test('끊긴 실행의 주소(하는 중): 안 바뀌었으면 요청 없이 되돌린 것으로', async () => {
    const f = mkFake({ users: { u: { userPrincipalName: up(26, '10101'), displayName: '가' } } });
    const r: ISaRun = {
      at: new Date(T0).toISOString(),
      by: 'admin@d',
      year: 2027,
      resetPassword: false,
      status: 'running',
      items: [{ kind: 'rename', label: '20101 가', userId: 'u', before: { upn: up(26, '10101') }, after: { upn: up(27, '20101') }, status: 'todo' }]
    };
    f.hist = { runs: [r] };
    f.clock.t = T0 + SA_LOCK_MS + 60000;
    const rb = await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(writes(f)).toEqual([]);
    expect(rb.rolledBackAt).toBeDefined();
    expect(rb.status).toBe('failed');
  });
  test('되돌리기 대상: 시험·되돌린 것 빼고 가장 최근 실제 실행', () => {
    const mk = (at: string, extra: Partial<ISaRun>): ISaRun => ({ at, by: 'a', year: 2027, resetPassword: false, status: 'done', items: [{ kind: 'rename', label: 'x', status: 'done' }], ...extra });
    const h: ISaHistory = {
      runs: [mk('2027-03-03T00:00:00Z', { test: true }), mk('2027-03-02T00:00:00Z', { rolledBackAt: 'x' }), mk('2027-03-01T00:00:00Z', {}), mk('2027-02-01T00:00:00Z', {})]
    };
    expect(rollbackTargetRun(h, Date.parse('2027-03-04T00:00:00Z'))!.at).toBe('2027-03-01T00:00:00Z');
  });
  test('바꾼 것이 없는 실행(모두 실패·건너뜀)은 되돌리기 대상 아님', () => {
    const h: ISaHistory = { runs: [{ at: 'a', by: 'a', year: 2027, resetPassword: false, status: 'failed', items: [{ kind: 'rename', label: 'x', status: 'failed' }, { kind: 'groupAdd', label: 'g', status: 'skipped' }] }] };
    expect(rollbackTargetRun(h)).toBeUndefined();
  });
  test('없는 기록', async () => {
    await expect(rollbackSaRun(depsOf(mkFake()), 'nope', { deleteCreated: true })).rejects.toThrow('찾지 못했습니다');
  });
});

// ======================= 5. 확인·읽기·결과 엑셀·오류 글 =======================

describe('다시 확인·읽기', () => {
  test('옛 주소 별칭·메일 확인 글', async () => {
    const f = mkFake({ users: { u: { userPrincipalName: up(27, '20101'), displayName: '가', mail: up(27, '20101'), proxyAddresses: [`smtp:${up(26, '10101')}`] } } });
    const it = { kind: 'rename' as const, label: 'x', userId: 'u', before: { upn: up(26, '10101') }, after: { upn: up(27, '20101') }, status: 'done' as const };
    expect(await checkAlias(fakeCall(f), it)).toBe('옛 주소 별칭 남음');
    f.users.u.proxyAddresses = [];
    f.users.u.mail = up(26, '10101');
    const t = await checkAlias(fakeCall(f), it);
    expect(t).toContain('아직 안 보임');
    expect(t).toContain('메일 기본 주소는 아직');
    f.users.u.userPrincipalName = 'other@' + D;
    expect(await checkAlias(fakeCall(f), it)).toContain('확인 필요');
  });
  test('다시 확인은 기록의 메모만 바꿈', async () => {
    const w = world();
    w.f.mailNoop = true;
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    Object.assign(w.f, { mailNoop: false });
    Object.keys(w.f.users).forEach((k) => (w.f.users[k].mail = w.f.users[k].userPrincipalName));
    const calls0 = writes(w.f).length;
    const r2 = await recheckRun(depsOf(w.f), r.at);
    expect(writes(w.f).length).toBe(calls0);
    expect(r2.items.find((x) => x.kind === 'rename')!.note).toContain('다시 확인');
  });
  test('계정이 너무 많아 다 못 읽으면 멈춤(못 찾아 새로 만드는 일 막기)', async () => {
    let n = 0;
    const call: SaCall = async <T,>(): Promise<T> => ({ value: [{ id: `x${n}`, userPrincipalName: `${n++}@d`, displayName: 'a' }], '@odata.nextLink': 'next' }) as unknown as T;
    await expect(loadDirStudents(call)).rejects.toThrow('모두 읽지 못했습니다');
  });
  test('학생 모양 계정만·반 그룹만·쓸 수 있는 라이선스만', async () => {
    const call: SaCall = async <T,>(m: string, p: string): Promise<T> => {
      if (p.indexOf('/users') === 0) return { value: [{ id: '1', userPrincipalName: '26_10101@d', displayName: 'a' }, { id: '2', userPrincipalName: 'kim@d', displayName: 'b' }] } as unknown as T;
      if (p.indexOf('/groups') === 0) return { value: [grp('1학년 1반'), grp('교직원')] } as unknown as T;
      return {
        value: [
          { skuId: 'a', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', consumedUnits: 1, prepaidUnits: { enabled: 10 }, capabilityStatus: 'Enabled' },
          { skuId: 'b', skuPartNumber: 'X', consumedUnits: 0, prepaidUnits: { enabled: 10 }, capabilityStatus: 'Suspended' }
        ]
      } as unknown as T;
    };
    expect((await loadDirStudents(call)).map((u) => u.id)).toEqual(['1']);
    expect((await loadClassGroups(call)).map((g) => g.displayName)).toEqual(['1학년 1반']);
    expect((await loadSkus(call)).map((s) => s.skuId)).toEqual(['a']);
  });
});

describe('결과 엑셀·오류 글·비밀번호 규칙', () => {
  test('못 찾음·확인 필요 학생은 새 계정 칸을 비움(엉뚱한 주소를 나눠 주지 않게)', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '못찾음'), ny(1, 1, 1, '새')] }));
    const rows = resultRows(p);
    const miss = rows.find((r) => r[3] === '못찾음')!;
    expect(miss[4]).toBe('');
    expect(rows.find((r) => r[3] === '새')![4]).toBe(up(27, '10101'));
  });
  test('결과: 실패한 학생은 실패로 표시', async () => {
    const w = world();
    w.f.fail = (m, p) => (m === 'POST' && p === '/users' ? { status: 403, message: 'denied' } : undefined);
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    expect(resultRows(w.plan, r).find((x) => x[3] === '새학생')![7]).toBe('실패');
  });
  test.each([
    [E(400, 'Another object with the same value for property proxyAddresses already exists.'), '다른 계정'],
    [E(400, 'Password does not meet complexity'), '비밀번호 규칙'],
    [E(400, 'License quota exceeded'), '라이선스'],
    [E(400, 'License assignment failed because of invalid usage location'), '사용 위치'],
    [E(0, 'Failed to fetch'), '인터넷'],
    [E(401, 'x'), '로그인'],
    [E(403, 'x'), '권한'],
    [E(404, 'x'), '찾지 못했습니다'],
    [E(429, 'x'), '바빠'],
    [E(500, 'x'), '서버 오류'],
    [E(418, 'teapot'), 'teapot']
  ])('오류 글 %#', (e, word) => expect(saErrText(e)).toContain(word));
  test.each([
    ['', '입력'],
    ['Ab1!', '8자'],
    ['abcdefgh', '3가지'],
    ['Abc 12345', '빈칸'],
    ['대진고Abc123!', '한글'],
    ['a'.repeat(257), '256자']
  ])('비밀번호 규칙: %s', (pw, word) => expect(passwordProblem(pw)).toContain(word));
  test('좋은 비밀번호', () => expect(passwordProblem('Daejin2027!')).toBeUndefined());
});

// ======================= 6. 검토 2회차에서 더한 안전장치 =======================

describe('2회차: 이름만 일치·이름 비교·계정 모양', () => {
  const a = acct(up(26, '10101'), '김하나');
  test('기본값: 이름으로만 찾은 학생은 바꾸지 않고 후보로 남김', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '김하나')], dir: [a], acceptByName: false }));
    expect(p.students[0]).toMatchObject({ action: 'unmatched', byName: true });
    expect(p.students[0].candidates).toEqual([a]);
    expect(planCounts(p)).toMatchObject({ rename: 0, byName: 0, byNameHeld: 1 });
  });
  test('이름으로만 찾은 학생을 직접 고르면 진행', () => {
    const p = buildPlan(input({ list: [ny(2, 4, 4, '김하나')], dir: [a], acceptByName: false, manual: { '20404': a.id } }));
    expect(p.students[0].action).toBe('rename');
  });
  test('이름 일부만 같으면(김민 ↔ 김민준) 다른 사람', () => {
    const m = acct(up(26, '10101'), '김민준');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김민', { 지난계정: m.userPrincipalName })], dir: [m] })))).toEqual(['conflict']);
  });
  test('이름 칸이 비어 있으면 통과시키지 않음', () => {
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '', { 지난계정: a.userPrincipalName })], dir: [a] })))).toEqual(['conflict']);
  });
  test('학교 서버에서 동기화되는 계정은 주소를 바꾸지 않음', () => {
    const sy = acct(up(26, '10101'), '김하나', { onPremisesSyncEnabled: true });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: sy.userPrincipalName })], dir: [sy] }));
    expect(p.students[0].action).toBe('conflict');
    expect(p.students[0].why).toContain('동기화');
  });
  test('숫자로 시작하는 교직원 계정(2019kim)은 학생 아님', () => {
    const t = acct('2019kim@' + D, '김하나');
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: t.userPrincipalName })], dir: [t] })))).toEqual(['conflict']);
  });
  test('열 이름이 「지난_계정」·「지난 학번」이어도 읽음', () => {
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난_계정: a.userPrincipalName })], dir: [a], acceptByName: false })))).toEqual(['rename']);
    expect(act(buildPlan(input({ list: [ny(2, 1, 1, '김하나', { '지난 학번': '10101' })], dir: [a], acceptByName: false })))).toEqual(['rename']);
  });
});

describe('2회차: 반 그룹에서 빠진 채 남지 않게', () => {
  const g11 = grp('1학년 1반');
  const g21 = grp('2학년 1반');
  const a = acct(up(26, '10101'), '김하나');
  const lost = acct(up(26, '10102'), '못찾을학생');
  test('못 찾은 학생이 있으면 누구 것인지 모르는 회원은 옛 반 그룹에 남김', () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(2, 1, 2, '전혀다른이름'), ny(1, 1, 1, '새')],
        dir: [a, lost],
        groupOf: { '1-1': g11, '2-1': g21 },
        members: { [g11.id]: [mem(a), mem(lost)] }
      })
    );
    const op = p.groups.find((g) => g.groupId === g11.id)!;
    expect(op.remove.map((m) => m.userId)).toEqual([a.id]);
  });
  test('못 찾은 학생이 없으면 모르는 회원도 정리', () => {
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(1, 1, 1, '새')], dir: [a, lost], groupOf: { '1-1': g11, '2-1': g21 }, members: { [g11.id]: [mem(a), mem(lost)] } }));
    expect(p.groups.find((g) => g.groupId === g11.id)!.remove.map((m) => m.userId).sort()).toEqual([a.id, lost.id].sort());
  });
  test('졸업 목록 학생은 못 찾은 학생이 있어도 3학년 그룹에서 뺌', () => {
    const g31 = grp('3학년 1반');
    const s3 = cur(3, 1, 1, '졸업생');
    const d3 = acct(s3.email as string, '졸업생');
    const p = buildPlan(input({ list: [ny(3, 1, 1, '전혀모름')], current: [s3], dir: [d3], groupOf: { '3-1': g31 }, members: { [g31.id]: [mem(d3)] } }));
    expect(p.students[0].action).toBe('unmatched');
    expect(p.groups.find((g) => g.groupId === g31.id)!.remove.map((m) => m.userId)).toEqual([d3.id]);
  });
  test('새 반 그룹에 못 넣으면 옛 반 그룹에서도 빼지 않음', async () => {
    const { f, plan, ids, g } = world();
    f.fail = (m, p) => (m === 'POST' && p === `/groups/${g.g21.id}/members/$ref` ? { status: 403, message: 'denied' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(f.members[g.g11.id]).toContain(ids.a);
    const rm = r.items.find((x) => x.kind === 'groupRemove' && x.userId === ids.a)!;
    expect(rm.status).toBe('skipped');
    expect(rm.error).toContain('옛 반 그룹에 남겨');
    // 다른 학생은 그대로 진행
    expect(f.members[g.g22.id]).toEqual([ids.b]);
  });
  test('넣기를 먼저 함(빼기 요청이 넣기 요청보다 뒤)', async () => {
    const { f, plan, ids, g } = world();
    await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    const add = f.calls.indexOf(`POST /groups/${g.g21.id}/members/$ref`);
    const rm = f.calls.indexOf(`DELETE /groups/${g.g11.id}/members/${ids.a}/$ref`);
    expect(add).toBeGreaterThanOrEqual(0);
    expect(rm).toBeGreaterThan(add);
  });
  test('Teams 팀 그룹 알아보기', () => {
    expect(isTeamGroup(grp('1학년 1반', { groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'] }))).toBe(true);
    expect(isTeamGroup(grp('1학년 1반'))).toBe(false);
  });
});

describe('2회차: 이어받기·되돌리기 빈틈', () => {
  test('만들기 응답이 끊겼는데 만든 때를 모르는 계정은 이어받지 않음', async () => {
    const { f, plan } = world();
    f.lose = (m, p) => m === 'POST' && p === '/users';
    const d = depsOf(f);
    const c = d.call;
    d.call = async <T,>(m: string, p: string, b?: unknown): Promise<T> => {
      const r = await c<T>(m, p, b).catch((e) => {
        // 만든 계정의 만든 때를 지움
        Object.keys(f.users).forEach((k) => f.users[k].userPrincipalName === up(27, '10101') && delete f.users[k].createdDateTime);
        throw e;
      });
      return r;
    };
    const r = await applySaPlan(d, plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'create')!.status).toBe('failed');
  });
  test('PC 시계가 1분 빨라도 끊긴 실행에서 만든 계정을 찾아 지움', async () => {
    const f = mkFake({ users: { made: { userPrincipalName: up(27, '10101'), displayName: '새', createdDateTime: new Date(T0 - 60000).toISOString() } } });
    const r: ISaRun = { at: new Date(T0).toISOString(), by: 'admin@d', year: 2027, resetPassword: false, status: 'failed', items: [{ kind: 'create', label: '10101 새', after: { upn: up(27, '10101') }, status: 'todo' }] };
    f.hist = { runs: [r] };
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.users.made).toBeUndefined();
  });
  test('되돌릴 계정이 지워져 있으면 되돌린 것으로(매번 실패로 남지 않음)', async () => {
    const w = world();
    const r = await applySaPlan(depsOf(w.f), w.plan, { password: PW, resetPassword: false });
    delete w.f.users[w.ids.a];
    Object.keys(w.f.members).forEach((k) => (w.f.members[k] = w.f.members[k].filter((x) => x !== w.ids.a)));
    const rb = await rollbackSaRun(depsOf(w.f), r.at, { deleteCreated: true });
    expect(rb.rolledBackAt).toBeDefined();
  });
  test('끝까지 안 간 주소 항목이 다른 주소면 이번 실행이 바꾼 것이 아니므로 되돌린 것으로', async () => {
    const f = mkFake({ users: { u: { userPrincipalName: 'other@' + D, displayName: '가' } } });
    const r: ISaRun = {
      at: new Date(T0).toISOString(),
      by: 'admin@d',
      year: 2027,
      resetPassword: false,
      status: 'failed',
      items: [{ kind: 'rename', label: '20101 가', userId: 'u', before: { upn: up(26, '10101') }, after: { upn: up(27, '20101') }, status: 'failed' }]
    };
    f.hist = { runs: [r] };
    const rb = await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(writes(f)).toEqual([]);
    expect(rb.rolledBackAt).toBeDefined();
    expect(f.users.u.userPrincipalName).toBe('other@' + D);
  });
});

// ======================= 7. 지금 학생 계정 명단(지급 명단) 받기 =======================

describe('지금 학생 계정 명단 받기', () => {
  const g11 = grp('1학년 1반');
  const g12 = grp('1학년 2반');
  const other = grp('2026 동아리');
  const skus = [{ skuId: 'S1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' }];
  const u = (upn: string, name: string, extra: Partial<IDirStudent> = {}): IDirStudent => ({ ...acct(upn, name), mail: upn, assignedLicenses: [{ skuId: 's1' }], accountEnabled: true, createdDateTime: '2026-03-02T01:00:00Z', ...extra });
  const a = u(up(26, '10102'), '10102 김하나');
  const b = u(up(26, '10101'), '이둘');
  const rowsOf = (dir: IDirStudent[], members: { [g: string]: { id: string }[] } = { [g11.id]: [{ id: a.id }, { id: b.id }] }): string[][] => accountListRows(dir, [g11, g12, other], members, skus);
  test('열 순서·학번 순·학년 반 번호·이름에서 학번 빼기', () => {
    const r = rowsOf([a, b]);
    expect(r[0].length).toBe(ACCOUNT_LIST_HEADERS.length);
    expect(r.map((x) => x[3])).toEqual(['10101', '10102']);
    expect(r[1].slice(0, 6)).toEqual(['1', '1', '2', '10102', '김하나', a.userPrincipalName]);
    expect(r[1][7]).toBe('1학년 1반');
    expect(r[1][9]).toBe('Office 365 A1 (학생)');
    expect(r[1][10]).toBe('사용');
    expect(r[1][11]).toBe('2026-03-02');
    expect(r[1][12]).toBe('');
  });
  test('선생님 계정·숫자로 시작하는 교직원 계정은 넣지 않음', () => {
    const r = rowsOf([a, u('kim@' + D, '김선생'), u('2019kim@' + D, '교직원')]);
    expect(r.length).toBe(1);
  });
  test('비밀번호 관련 값은 어디에도 없음', () => {
    expect(ACCOUNT_LIST_HEADERS.join(' ')).not.toContain('비밀번호');
  });
  test('반 그룹 없음·여러 개·학번 반과 다른 그룹 알림', () => {
    expect(rowsOf([a], {})[0][12]).toContain('반 그룹 없음');
    expect(rowsOf([a], { [g11.id]: [{ id: a.id }], [g12.id]: [{ id: a.id }] })[0][12]).toContain('여러 반 그룹');
    // 같은 반 그룹 둘(보안 그룹 + 메일 그룹)은 알리지 않음
    const mailG = grp('1-1 학부모 안내', { mailEnabled: true, securityEnabled: false });
    const withMail = accountListRows([a], [g11, mailG], { [g11.id]: [{ id: a.id }], [mailG.id]: [{ id: a.id }] }, skus)[0];
    expect(withMail[12]).toBe('');
    // 학부모 안내 같은 배포 목록은 반 그룹 칸에 안 넣음
    expect(withMail[7]).toBe('1학년 1반');
    expect(rowsOf([a], { [g12.id]: [{ id: a.id }] })[0][12]).toContain('학번 반과 그룹 반이 다름');
  });
  test('반 모양이 아닌 그룹 회원이어도 반 그룹 칸에는 넣지 않음(목록에 없는 그룹)', () => {
    const r = accountListRows([a], [g11], { [g11.id]: [{ id: a.id }], [other.id]: [{ id: a.id }] }, skus);
    expect(r[0][7]).toBe('1학년 1반');
  });
  test('라이선스 없음·모르는 라이선스·로그인 막힘·동기화 계정', () => {
    const r = rowsOf([u(up(26, '10101'), '가', { assignedLicenses: [], accountEnabled: false, onPremisesSyncEnabled: true })], { [g11.id]: [{ id: `u-${up(26, '10101')}` }] });
    expect(r[0][10]).toBe('막힘');
    expect(r[0][12]).toContain('라이선스 없음');
    expect(r[0][12]).toContain('로그인 막힘');
    expect(r[0][12]).toContain('동기화');
    expect(rowsOf([u(up(26, '10101'), '가', { assignedLicenses: [{ skuId: 'zz12345678' }] })])[0][9]).toBe('(이름 모름 zz123456)');
  });
  test('라이선스 목록을 못 읽으면(권한 없음) 개수만', () => {
    expect(accountListRows([a], [g11], {}, [])[0][9]).toBe('있음 1개');
    expect(accountListRows([u(up(26, '10101'), '가', { assignedLicenses: [] })], [g11], {}, [])[0][9]).toBe('');
  });
  test('지난 학년도 주소(졸업·전출?)는 알리고 뒤로', () => {
    const now1 = u(up(27, '30101'), '새삼학년');
    const now2 = u(up(27, '10101'), '신입');
    const old = u(up(26, '30101'), '졸업생');
    const r = rowsOf([old, now1, now2], {});
    expect(r.map((x) => x[5])).toEqual([now2.userPrincipalName, now1.userPrincipalName, old.userPrincipalName]);
    expect(r[2][12]).toContain('지난 학년도 주소(26_');
    expect(r[0][12]).not.toContain('학년도 주소');
  });
  test('학번이 5자리가 아니면 학년·반·번호 칸은 비우고 뒤로', () => {
    const r = rowsOf([u('1234@' + D, '네자리'), a], {});
    expect(r[1].slice(0, 4)).toEqual(['', '', '', '1234']);
    expect(r[1][12]).toContain('5자리가 아님');
  });
  test('빈 목록', () => expect(accountListRows([], [], {}, [])).toEqual([]));
});

describe('반별 지급 명단 시트', () => {
  const g31 = grp('3학년 1반');
  const u = (upn: string, name: string, extra: Partial<IDirStudent> = {}): IDirStudent => ({ ...acct(upn, name), accountEnabled: true, ...extra });
  test('로그인 막힘·학년도 없는 주소·학번 모양 아님은 반별 시트에서 뺌(전체에는 있음)', () => {
    const l = accountList([u(up(26, '30101'), '가'), u(up(26, '30102'), '나', { accountEnabled: false }), u('30103@' + D, '다'), u(up(26, '40101'), '라')], [g31], {}, []);
    expect(l.rows.length).toBe(4);
    expect(l.sheets.map((x) => x.name)).toEqual(['3-1']);
    expect(l.sheets[0].rows.map((r) => r[1])).toEqual(['30101']);
    expect(l.excluded).toBe(3);
    expect(l.sheets[0].rows[0]).toEqual(['1', '30101', '가', up(26, '30101'), '', '', '']);
  });
  test('전환 중(26_·27_ 섞임)이면 학년도마다 시트, 같은 반에 섞이지 않음', () => {
    const l = accountList([u(up(26, '30101'), '졸업생'), u(up(27, '30101'), '새삼학년'), u(up(27, '30102'), '둘')], [g31], {}, []);
    expect(l.prefixes).toEqual(['27', '26']);
    expect(l.sheets.map((x) => x.name)).toEqual(['27_3-1', '26_3-1']);
    expect(l.sheets[0].rows.map((r) => r[2])).toEqual(['새삼학년', '둘']);
  });
  test('다른 도메인(교육청 공용 등) 계정은 넣지 않음', () => {
    const l = accountList([u(up(26, '30101'), '우리'), u('26_30101@other.kr', '남의 학교')], [g31], {}, [], D);
    expect(l.rows.map((r) => r[4])).toEqual(['우리']);
  });
  test('학번 반과 그룹 반이 다르면 비고에 표시', () => {
    const a = u(up(26, '30101'), '가');
    const l = accountList([a], [g31, grp('3학년 2반')], { 'g-3학년 2반': [{ id: a.id }] }, []);
    expect(l.sheets[0].rows[0][6]).toBe('반 그룹 확인');
  });
  test('이름 속 8자리 숫자는 지우지 않음', () => {
    expect(accountList([u(up(26, '30101'), '가12345678')], [], {}, []).rows[0][4]).toBe('가12345678');
  });
  test('1200명도 빠르게', () => {
    const dir: IDirStudent[] = [];
    for (let g = 1; g <= 3; g++) for (let c = 1; c <= 10; c++) for (let n = 1; n <= 40; n++) dir.push(u(up(26, sid(g, c, n)), `학생${n}`));
    const t = Date.now();
    const l = accountList(dir, [], {}, []);
    expect(Date.now() - t).toBeLessThan(2000);
    expect(l.sheets.length).toBe(30);
    expect(l.sheets.reduce((x, s) => x + s.rows.length, 0)).toBe(1200);
  });
});

// ======================= 올리기 양식(빈 양식·지금 명단 받기 첫 시트) =======================

describe('올리기 양식: 받은 명단을 고쳐 그대로 올리기', () => {
  const g11 = grp('1학년 1반');
  const skus = [{ skuId: 'S1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' }];
  const u = (upn: string, name: string, extra: Partial<IDirStudent> = {}): IDirStudent => ({ ...acct(upn, name), mail: upn, assignedLicenses: [{ skuId: 's1' }], accountEnabled: true, ...extra });
  const a = u(up(26, '10305'), '10305 김하나');
  const b = u(up(26, '20101'), '이둘');
  const c = u(up(26, '30101'), '박셋');
  const listOf = (dir: IDirStudent[]): ReturnType<typeof accountList> => accountList(dir, [g11], {}, skus, D);
  /** 엑셀 시트 줄처럼(머리글 + 줄) */
  const sheet = (rows: string[][]): string[][] => withRosterName([UPLOAD_HEADERS.slice(), ...rows]);

  test('머리글은 앱이 학생 명단으로 알아봄(빈 양식도)', () => {
    expect(detectKind(sheet([]))).toBe('student');
    expect(readStudents(sheet([])).list).toEqual([]);
  });
  test('양식에 학번·계정·비밀번호 열이 없음(학년·반·번호와 어긋나거나 새 주소로 오해되지 않게)', () => {
    const h = UPLOAD_HEADERS.map((x) => x.replace(/\s/g, ''));
    expect(h).not.toContain('학번');
    expect(h).not.toContain('계정');
    expect(UPLOAD_HEADERS.join(' ') + UPLOAD_HELP.join(' ')).not.toMatch(/비밀번호/);
  });
  test('받은 명단: 새 학년·반·번호는 비우고 표시 이름·새 계정(지금 주소)·지난 학번·지난 계정을 채움, 학번 순', () => {
    const l = listOf([c, b, a]);
    expect(l.upload.map((r) => r.slice(0, 9))).toEqual([
      ['', '', '', '', '', '10305 김하나', a.userPrincipalName, '10305', a.userPrincipalName],
      ['', '', '', '', '', '이둘', b.userPrincipalName, '20101', b.userPrincipalName],
      ['', '', '', '', '', '박셋', c.userPrincipalName, '30101', c.userPrincipalName]
    ]);
    expect(l.upload[0][17]).toContain('지금 1학년 3반 5번');
    expect(l.upload[2][17]).toContain('졸업이면 이 줄 지우기');
    expect(l.upload[0][17]).not.toContain('졸업');
  });
  test('그대로 올리면(학년·반·번호 빈칸) 막힘: 잘못 바뀌지 않음', () => {
    const r = readStudents(sheet(listOf([a, b]).upload));
    expect(r.list.length).toBe(0);
    expect(r.issues.some((i) => i.level === 'error' && /비었거나/.test(i.text))).toBe(true);
  });
  test('새 학년·반·번호를 채우고 졸업생 줄을 지우면 지난 계정으로 정확히 찾아 주소를 바꿈', () => {
    const up1 = listOf([a, b, c]).upload.filter((r) => !/졸업/.test(r[17]));
    // '새 계정' 칸을 비우면 앱이 새 학년도 규칙으로 정함
    const filled = up1.map((r) => (r[7] === '10305' ? ['2', '4', '7', ...r.slice(3, 6), '', ...r.slice(7)] : ['3', '2', '9', ...r.slice(3, 6), '', ...r.slice(7)]));
    // 신입생 한 줄 더하기
    filled.push(['1', '1', '1', '최', '신입', '', '', '', '']);
    const rows = sheet(filled);
    expect(detectKind(rows)).toBe('student');
    const r = readStudents(rows);
    expect(r.issues.filter((i) => i.level === 'error')).toEqual([]);
    expect(r.list.map((s) => s.id)).toEqual(['20407', '30209', '10101']);
    expect(r.list[0].email).toBeUndefined();
    const p = buildPlan(input({ list: r.list, dir: [a, b, c], acceptByName: false }));
    const byName = (n: string): ISaPlan['students'][number] => p.students.filter((s) => s.name === n)[0];
    expect(byName('김하나').action).toBe('rename');
    expect(byName('김하나').fromUpn).toBe(a.userPrincipalName);
    expect(byName('김하나').toUpn).toBe(up(27, '20407'));
    expect(byName('이둘').fromUpn).toBe(b.userPrincipalName);
    expect(byName('이둘').toUpn).toBe(up(27, '30209'));
    expect(byName('최신입').action).toBe('create');
    // 졸업생(박셋) 계정은 건드리지 않음
    expect(p.students.some((s) => s.fromUpn === c.userPrincipalName)).toBe(false);
  });
  test('엑셀이 학번을 숫자로 읽어도(10305) 지난 학번으로 찾음', () => {
    const r = readStudents(sheet([['2', '4', '7', '', '', '김하나', '', '10305', '']]));
    const p = buildPlan(input({ list: r.list, dir: [a], acceptByName: false }));
    expect(p.students[0].action).toBe('rename');
    expect(p.students[0].fromUpn).toBe(a.userPrincipalName);
  });
  test('지난 계정과 이름이 다르면(줄 밀림) 바꾸지 않음', () => {
    const r = readStudents(sheet([['2', '4', '7', '', '', '이둘', '', '', a.userPrincipalName]]));
    const p = buildPlan(input({ list: r.list, dir: [a, b], acceptByName: false }));
    expect(p.students[0].action).toBe('conflict');
  });
  test('참고 칸에 "전출" 같은 글이 있어도 전출로 보지 않음(읽지 않는 칸)', () => {
    const r = readStudents(sheet([['2', '4', '7', '', '', '김하나', '', '10305', '', '', '', '', '', '', '', '', '전출 예정 확인']]));
    expect(r.issues.some((i) => /전출/.test(i.text))).toBe(false);
  });
  test('지난 학년도 주소·학번 모양 아닌 계정은 양식에서 빼고, 뺀 수를 알려 줌', () => {
    const old = u(up(25, '30109'), '졸업생');
    const odd = u(`26_1010@${D}`, '네자리');
    const l = listOf([a, b, old, odd]);
    expect(l.upload.map((r) => r[5])).toEqual(['10305 김하나', '이둘']);
    expect(l.rows.length).toBe(4);
    expect(l.uploadOtherYear).toBe(1);
    expect(l.uploadPrefix).toBe('26');
  });
  test('로그인 막힌 학생(휴학 등)은 양식에 넣고 참고 칸에 알림(빠지면 복학 때 새 계정이 또 생김), 지급 명단에서는 뺌', () => {
    const off = u(up(26, '10102'), '쉼', { accountEnabled: false });
    const l = listOf([a, off]);
    expect(l.upload.map((r) => r[5])).toEqual(['쉼', '10305 김하나']);
    expect(l.upload[0][17]).toContain('로그인 막힘');
    expect(l.upload[0][17]).not.toMatch(/로그인 막힘.*로그인 막힘/);
    expect(l.upload[0][17]).not.toMatch(/, ,|, $|^, /);
    expect(l.sheets.reduce((x, sh) => x + sh.rows.length, 0)).toBe(1);
  });
  test('양식 머리글 중 학년·반·번호 말고는 앱이 아는 칸 이름과 겹치지 않음(나중에 별칭이 늘어도 잡히게)', () => {
    expect(UPLOAD_HEADERS.slice(0, 3).map((h) => fieldOfHeader(h))).toEqual(['grade', 'cls', 'num']);
    expect(UPLOAD_HEADERS.slice(3).every((h) => fieldOfHeader(h) === undefined)).toBe(true);
  });
  test('전환 중(27_이 더 많음): 양식은 27_ 학생만, 26_ 학생 수를 따로 알려 줌', () => {
    const n1 = u(up(27, '20101'), '가'), n2 = u(up(27, '20102'), '나');
    const l = listOf([a, n1, n2]);
    expect(l.uploadPrefix).toBe('27');
    expect(l.upload.map((r) => r[5])).toEqual(['가', '나']);
    expect(l.uploadOtherYear).toBe(1);
  });
  test('주소에 학년도가 없는 학교(10101@)도 양식을 채움', () => {
    const l = listOf([u(`10101@${D}`, '김가'), u(`20202@${D}`, '이나')]);
    expect(l.upload.map((r) => r[7])).toEqual(['10101', '20202']);
  });
  test('다른 도메인 계정은 양식에 없음', () => {
    const l = listOf([a, u('26_10109@other.kr', '남의')]);
    expect(l.upload.length).toBe(1);
  });
  test('학생이 없으면 양식 줄 없음', () => {
    expect(listOf([]).upload).toEqual([]);
  });
});

// ======================= 반 메일 그룹(110@)·라이선스 칸 =======================

describe('반 그룹: 메일 주소 앞 세 자리로 찾기·메일 그룹은 명령 파일로', () => {
  const dl = (mail: string, name = mail.split('@')[0]): ISaGroup => grp(name, { mail, mailEnabled: true, securityEnabled: false, groupTypes: [] });
  test('110@ = 1학년 10반, 101@ = 1학년 1반, 311@ = 3학년 11반', () => {
    expect(classOfGroup({ displayName: '110', mail: `110@${D}` })).toEqual({ grade: 1, cls: 10 });
    expect(classOfGroup({ displayName: '대진 101', mail: `101@${D}` })).toEqual({ grade: 1, cls: 1 });
    expect(classOfGroup({ displayName: 'x', mail: `311@${D}` })).toEqual({ grade: 3, cls: 11 });
  });
  test('반 모양이 아닌 메일(400@, 100@, 125@, 1101@, 교사)은 반 그룹 아님', () => {
    ['400', '100', '125', '1101', 'teachers', '10'].forEach((x) => expect(classOfGroup({ displayName: x, mail: `${x}@${D}` })).toBeUndefined());
  });
  test('이름이 반 모양이면 이름이 먼저', () => {
    expect(classOfGroup({ displayName: '2학년 3반', mail: `110@${D}` })).toEqual({ grade: 2, cls: 3 });
  });
  test('배포 목록·메일 사용 보안 그룹 = 명령 파일, Microsoft 365 그룹·보안 그룹 = 앱이 직접', () => {
    expect(groupViaExchange(dl(`110@${D}`))).toBe(true);
    expect(groupViaExchange(grp('x', { mail: `110@${D}`, mailEnabled: true, securityEnabled: true }))).toBe(true);
    expect(groupViaExchange(grp('x', { mail: `110@${D}`, mailEnabled: true, groupTypes: ['Unified'] }))).toBe(false);
    expect(groupViaExchange(grp('1학년 1반'))).toBe(false);
    expect(groupEditable(dl(`110@${D}`))).toBe(false);
    expect(groupEditable(grp('1학년 1반'))).toBe(true);
  });
  test('메일 그룹 회원 바꾸기는 실행 항목에 넣지 않고 명령 파일로', async () => {
    const a = acct(up(26, '10101'), '김하나');
    const g110 = dl(`110@${D}`);
    const g201 = dl(`201@${D}`);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a], groupOf: { '1-10': g110, '2-1': g201 }, members: { [g110.id]: [mem(a)], [g201.id]: [] } }));
    expect(p.groups.every((g) => g.exchange)).toBe(true);
    expect(planCounts(p).groupAdd + planCounts(p).groupRemove).toBe(0);
    expect(planCounts(p).exAdd).toBe(1);
    expect(planCounts(p).exRemove).toBe(0); // 1-10은 새 명단 학년(2)이 아님
    expect(itemsOf(p).some((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove')).toBe(false);
    const sc = exchangeScript(p) as string;
    expect(sc).toContain(`Add-M '201@${D}' '${up(27, '20101')}'`);
    expect(sc).toContain('param([switch]$Undo)');
    expect(sc).toContain(`Remove-M '201@${D}' '${up(27, '20101')}'`); // 되돌리기
    expect(sc.indexOf('param(')).toBeLessThan(sc.indexOf('$ErrorActionPreference'));
    expect(sc).not.toMatch(/password|비밀번호/i);
  });
  test('같은 학년 안에서 반을 옮기면 옛 메일 그룹에서 빼는 줄도 만듦(새 주소로)', () => {
    const a = acct(up(26, '20101'), '김하나');
    const g201 = dl(`201@${D}`);
    const g202 = dl(`202@${D}`);
    const p = buildPlan(input({ year: 2027, list: [ny(2, 2, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a], groupOf: { '2-1': g201, '2-2': g202 }, members: { [g201.id]: [mem(a)], [g202.id]: [] } }));
    const sc = exchangeScript(p) as string;
    expect(sc).toContain(`Add-M '202@${D}' '${up(27, '20201')}'`);
    expect(sc).toContain(`Remove-M '201@${D}' '${up(27, '20201')}'`);
    // 넣기가 빼기보다 먼저
    expect(sc.indexOf("Add-M '202@")).toBeLessThan(sc.indexOf("Remove-M '201@"));
  });
  test('실행 결과에서 주소 바꾸기가 실패한 학생은 옛 주소로, 만들기 실패한 학생은 넣지 않음', () => {
    const a = acct(up(26, '10101'), '김하나');
    const g201 = dl(`201@${D}`);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(2, 1, 2, '새학생')], dir: [a], createUnmatched: true, groupOf: { '2-1': g201 }, members: { [g201.id]: [] } }));
    const run = { items: [
      { kind: 'rename', userId: a.id, status: 'failed', before: { upn: a.userPrincipalName }, after: { upn: up(27, '20101') }, label: '' },
      { kind: 'create', status: 'failed', after: { upn: up(27, '20102') }, label: '' }
    ] } as unknown as ISaRun;
    const sc = exchangeScript(p, run) as string;
    expect(sc).toContain(`Add-M '201@${D}' '${a.userPrincipalName}'`);
    expect(sc).not.toContain(`Add-M '201@${D}' '${up(27, '20102')}'`);
    expect(sc).toContain('만들기 실패로 건너뜀');
  });
  test('작은따옴표가 든 이름·주소도 명령이 깨지지 않음', () => {
    const a = acct(up(26, '10101'), "O'Neil");
    const g = dl(`201@${D}`, "2-1 O'Group");
    const p = buildPlan(input({ list: [ny(2, 1, 1, "O'Neil", { 지난계정: a.userPrincipalName })], dir: [a], groupOf: { '2-1': g }, members: { [g.id]: [] } }));
    const sc = exchangeScript(p) as string;
    expect(sc).toMatch(/Add-M '201@[^']+' '27_20101@[^']+' {2}# O'Neil/);
  });
  test('메일 그룹이 없으면 명령 파일 없음', () => {
    expect(exchangeScript(buildPlan(input({ list: [ny(1, 1, 1, '가')] })))).toBeUndefined();
  });
  test("'반 그룹' 칸: 주소·앞부분·이름으로 찾고 그 그룹에 넣음(반 그룹 대신)", () => {
    const sec = grp('2학년 1반');
    const other = dl(`203@${D}`);
    expect(findGroupByText([sec, other], `203@${D}`)).toBe(other);
    expect(findGroupByText([sec, other], '203')).toBe(other);
    expect(findGroupByText([sec, other], '2학년1반')).toBe(sec);
    expect(findGroupByText([sec, other], '999')).toBeUndefined();
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '203' })], dir: [a], allGroups: [sec, other], groupOf: { '2-1': sec }, members: { [sec.id]: [mem(a)], [other.id]: [] } }));
    const toOther = p.groups.find((g) => g.groupId === other.id);
    expect(toOther && toOther.add.map((x) => x.upn)).toEqual([up(27, '20101')]);
    const fromSec = p.groups.find((g) => g.groupId === sec.id);
    expect(fromSec && fromSec.remove.map((x) => x.userId)).toEqual([a.id]);
  });
  test("'반 그룹' 칸을 못 찾으면 그 학생 그룹은 건드리지 않음(옛 반에서도 안 뺌)", () => {
    const sec = grp('2학년 1반');
    const old = grp('1학년 1반');
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '없는그룹' })], dir: [a], allGroups: [sec, old], groupOf: { '2-1': sec, '1-1': old }, members: { [sec.id]: [], [old.id]: [mem(a)] } }));
    expect(p.groups.some((g) => g.add.some((x) => x.userId === a.id) || g.remove.some((x) => x.userId === a.id))).toBe(false);
    expect(p.columnIssues[0].text).toContain('없는그룹');
    expect(p.students[0].action).toBe('rename'); // 주소 바꾸기는 그대로
  });
});

describe('라이선스 칸', () => {
  const A1 = { skuId: 'A1-ID', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 100, consumed: 90 };
  const A3 = { skuId: 'A3-ID', skuPartNumber: 'M365EDU_A3_STUDENT', enabled: 10, consumed: 10 };
  const skus = [A1, A3];
  test('이름·부품 번호·남은 수 붙은 글·없음을 알아봄', () => {
    expect(parseLicenses('Office 365 A1 (학생)', skus).ids).toEqual(['A1-ID']);
    expect(parseLicenses('office365a1(학생) · 남은 3개', skus).ids).toEqual(['A1-ID']);
    expect(parseLicenses('M365EDU_A3_STUDENT, Office 365 A1 (학생)', skus).ids).toEqual(['A3-ID', 'A1-ID']);
    expect(parseLicenses('없음', skus)).toEqual({ ids: [], unknown: [] });
    expect(parseLicenses('A5', skus).unknown).toEqual(['A5']);
  });
  const st = (extra: Partial<IDirStudent> = {}): IDirStudent => acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1-ID' }], usageLocation: 'KR', ...extra });
  const planOf = (lic: string, a: IDirStudent): ISaPlan => buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: lic })], dir: [a], skus }));
  test('비우면 바꾸지 않음', () => {
    expect(planOf('', st()).licenses).toEqual([]);
  });
  test('지금과 같으면 바꾸지 않음', () => {
    expect(planOf('Office 365 A1 (학생)', st()).licenses).toEqual([]);
  });
  test('다른 것을 적으면 넣고 지금 것은 뺌(한 번에)', () => {
    const l = planOf('Microsoft 365 A3 (학생)', st()).licenses[0];
    expect(l.add).toEqual(['A3-ID']);
    expect(l.remove).toEqual(['A1-ID']);
  });
  test('없음이면 모두 회수', () => {
    expect(planOf('없음', st()).licenses[0]).toMatchObject({ add: [], remove: ['A1-ID'] });
  });
  test('그룹으로 받은 라이선스는 빼지 않고 알림', () => {
    const p = planOf('없음', st({ licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: 'g1' }] }));
    expect(p.licenses).toEqual([]);
    expect(p.columnIssues[0].text).toContain('그룹으로 받은');
  });
  test('모르는 라이선스 이름이면 그 학생 라이선스만 안 바꾸고 주소는 바꿈', () => {
    const p = planOf('A5 학생', st());
    expect(p.licenses).toEqual([]);
    expect(p.students[0].action).toBe('rename');
    expect(p.columnIssues[0].text).toContain('A5 학생');
  });
  test('사용 위치가 없으면 먼저 넣도록 표시', () => {
    expect(planOf('Microsoft 365 A3 (학생)', st({ usageLocation: undefined })).licenses[0].noLocation).toBe(true);
  });
  test('구독 목록을 못 읽었으면 적용하지 않고 알림', () => {
    const a = st();
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: '없음' })], dir: [a] }));
    expect(p.licenses).toEqual([]);
    expect(p.columnIssues.length).toBe(1);
  });
  test('못 찾은·확인 필요 학생은 라이선스도 안 바꿈', () => {
    const a = st();
    const p = buildPlan(input({ list: [ny(2, 1, 1, '박둘', { 지난계정: a.userPrincipalName, 라이선스: '없음' })], dir: [a], skus }));
    expect(p.students[0].action).toBe('conflict');
    expect(p.licenses).toEqual([]);
  });
  test('새 계정은 칸의 라이선스로 만듦(없음이면 넣지 않음)', () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새', { 라이선스: 'Microsoft 365 A3 (학생)' }), ny(1, 1, 2, '둘', { 라이선스: '없음' }), ny(1, 1, 3, '셋')], skus }));
    const it = itemsOf(p).filter((x) => x.kind === 'create');
    expect(it.map((x) => x.licAdd)).toEqual([['A3-ID'], [], undefined]);
  });
  test('모자라는 라이선스 알림(새 계정 + 넣기 − 빼기)', () => {
    const a = st();
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: 'Microsoft 365 A3 (학생)' }), ny(1, 1, 1, '새', { 라이선스: 'Microsoft 365 A3 (학생)' })], dir: [a], skus }));
    expect(licenseShort(p, skus)).toEqual([{ skuId: 'A3-ID', name: 'Microsoft 365 A3 (학생)', need: 2, free: 0 }]);
    // 빼는 A1은 남는 쪽이라 알림 없음
    expect(licenseShort(p, skus).some((x) => x.skuId === 'A1-ID')).toBe(false);
  });
  test('한 명 먼저(restrictPlan)에는 그 학생 라이선스만', () => {
    const a = st();
    const b = acct(up(26, '10102'), '이둘', { assignedLicenses: [{ skuId: 'A1-ID' }] });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: '없음' }), ny(2, 1, 2, '이둘', { 지난계정: b.userPrincipalName, 라이선스: '없음' })], dir: [a, b], skus }));
    expect(restrictPlan(p, '20101').licenses.map((l) => l.id)).toEqual(['20101']);
  });
});

describe('바꾸기: 라이선스', () => {
  const skus = [
    { skuId: 'A1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 100, consumed: 1 },
    { skuId: 'A3', skuPartNumber: 'M365EDU_A3_STUDENT', enabled: 100, consumed: 1 }
  ];
  const setup = (lic: string, loc?: string): { f: IFake; plan: ISaPlan; id: string } => {
    const a = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1' }], usageLocation: loc });
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: '김하나', assignedLicenses: [{ skuId: 'A1' }], usageLocation: loc } } });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: lic })], dir: [a], skus }));
    return { f, plan, id: a.id };
  };
  test('넣기·빼기를 한 번에, 되돌리면 원래대로', async () => {
    const { f, plan, id } = setup('Microsoft 365 A3 (학생)', 'KR');
    const r = await applySaPlan(depsOf(f), plan, { resetPassword: false });
    expect(r.status).toBe('done');
    expect(f.users[id].assignedLicenses).toEqual([{ skuId: 'A3' }]);
    expect(f.calls.filter((c) => /assignLicense/.test(c)).length).toBe(1);
    const rb = await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(rb.rolledBackAt).toBeTruthy();
    expect(f.users[id].assignedLicenses).toEqual([{ skuId: 'A1' }]);
  });
  test('사용 위치가 없으면 KR을 먼저 넣고 라이선스', async () => {
    const { f, plan, id } = setup('Microsoft 365 A3 (학생)');
    const r = await applySaPlan(depsOf(f), plan, { resetPassword: false });
    expect(r.status).toBe('done');
    expect(f.users[id].usageLocation).toBe('KR');
  });
  test('실패하면 실패로 남고, 되돌리기는 실제로 바뀐 것만(아무것도 안 바뀌었으면 호출 없음)', async () => {
    const { f, plan, id } = setup('Microsoft 365 A3 (학생)', 'KR');
    f.fail = (m, p) => (/assignLicense/.test(p) ? { status: 400, message: 'not enough licenses' } : undefined);
    const r = await applySaPlan(depsOf(f), plan, { resetPassword: false });
    const it = r.items.find((x) => x.kind === 'license') as ISaItem;
    expect(it.status).toBe('failed');
    expect(it.error).toContain('남은 라이선스');
    f.fail = undefined;
    const before = f.calls.length;
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.calls.slice(before).some((c) => /assignLicense/.test(c))).toBe(false);
    expect(f.users[id].assignedLicenses).toEqual([{ skuId: 'A1' }]);
  });
  test('응답만 끊겼으면 다시 읽어 된 것으로', async () => {
    const { f, plan } = setup('Microsoft 365 A3 (학생)', 'KR');
    let once = true;
    f.lose = (m, p) => {
      if (/assignLicense/.test(p) && once) {
        once = false;
        return true;
      }
      return false;
    };
    const r = await applySaPlan(depsOf(f), plan, { resetPassword: false });
    expect((r.items.find((x) => x.kind === 'license') as ISaItem).status).toBe('done');
  });
  test('테스트 주소에서는 라이선스도 안 바꿈', async () => {
    const { f, plan, id } = setup('없음', 'KR');
    const r = await applySaPlan(depsOf(f, { test: true }), plan, { resetPassword: false });
    expect(r.items.every((x) => x.status === 'simulated')).toBe(true);
    expect(f.users[id].assignedLicenses).toEqual([{ skuId: 'A1' }]);
  });
  test('새 계정: 칸의 라이선스가 화면에서 고른 것보다 먼저', async () => {
    const f = mkFake();
    const plan = buildPlan(input({ list: [ny(1, 1, 1, '새', { 라이선스: 'Microsoft 365 A3 (학생)' }), ny(1, 1, 2, '둘')], skus }));
    await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false, skuId: 'A1' });
    const byName = (n: string): IUser => Object.values(f.users).find((u) => u.displayName.indexOf(n) >= 0) as IUser;
    expect(byName('새').assignedLicenses).toEqual([{ skuId: 'A3' }]);
    expect(byName('둘').assignedLicenses).toEqual([{ skuId: 'A1' }]);
  });
});

describe('검토 1회차: 반 그룹 칸·라이선스 칸 안전', () => {
  const sec21 = grp('2학년 1반');
  const old11 = grp('1학년 1반');
  const a = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1' }], usageLocation: 'KR' });
  test("'반 그룹' 칸에 동적 그룹을 적으면 그 학생 그룹은 건드리지 않음(옛 반에서도 안 뺌)", () => {
    const dyn = grp('2학년 1반 자동', { groupTypes: ['DynamicMembership'], mail: `299@${D}` });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '2학년 1반 자동' })], dir: [a], allGroups: [sec21, old11, dyn], groupOf: { '2-1': sec21, '1-1': old11 }, members: { [sec21.id]: [], [old11.id]: [mem(a)], [dyn.id]: [] } }));
    expect(p.groups.some((g) => g.remove.some((x) => x.userId === a.id) || g.add.some((x) => x.userId === a.id))).toBe(false);
    expect(p.columnIssues[0].kind).toBe('group');
  });
  test("'반 그룹' 칸에만 나온 그룹은 넣기만(그 그룹의 다른 학생은 빼지 않음)", () => {
    const g3 = grp('3학년 5반');
    const other = acct(up(26, '30501'), '삼학년');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '3학년 5반' })], dir: [a, other], allGroups: [sec21, g3], groupOf: { '2-1': sec21 }, members: { [sec21.id]: [], [g3.id]: [mem(other)] } }));
    const op = p.groups.find((g) => g.groupId === g3.id);
    expect(op && op.add.length).toBe(1);
    expect(op && op.remove.length).toBe(0);
  });
  test('새 계정 라이선스 칸을 못 알아보면 화면 기본 라이선스도 넣지 않음', () => {
    const skus = [{ skuId: 'A1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' }];
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새', { 라이선스: 'A5 모름' })], skus }));
    expect(itemsOf(p).find((x) => x.kind === 'create')?.licAdd).toEqual([]);
    expect(p.columnIssues[0].text).toContain('라이선스 없이');
  });
  test('같은 라이선스를 직접·그룹으로 둘 다 받았으면 직접 것만 빼고 경고하지 않음', () => {
    const skus = [{ skuId: 'A1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' }];
    const b = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1' }], licenseAssignmentStates: [{ skuId: 'A1' }, { skuId: 'A1', assignedByGroup: 'g' }] });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: b.userPrincipalName, 라이선스: '없음' })], dir: [b], skus }));
    expect(p.licenses[0].remove).toEqual(['A1']);
    expect(p.columnIssues).toEqual([]);
  });
  test('명령 파일: 못 찾음(couldn\'t be found)은 성공으로 세지 않음', () => {
    const dl = grp('201', { mail: `201@${D}`, mailEnabled: true, securityEnabled: false });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a], groupOf: { '2-1': dl }, members: { [dl.id]: [] } }));
    const sc = exchangeScript(p) as string;
    expect(sc).not.toMatch(/couldn't be found\|not found"\) \{ \$script:ok/);
    expect(sc).toMatch(/isn't a member\|is not a member"\) \{ \$script:ok\+\+/);
  });
});

describe('검토 2회차', () => {
  test('명령 파일: 새 그룹에 넣지 못한 학생은 옛 그룹에서 빼지 않음', () => {
    const a = acct(up(26, '20101'), '김하나');
    const g201 = grp('201', { mail: `201@${D}`, mailEnabled: true, securityEnabled: false });
    const g202 = grp('202', { mail: `202@${D}`, mailEnabled: true, securityEnabled: false });
    const p = buildPlan(input({ list: [ny(2, 2, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a], groupOf: { '2-1': g201, '2-2': g202 }, members: { [g201.id]: [mem(a)], [g202.id]: [] } }));
    const sc = exchangeScript(p) as string;
    expect(sc).toContain('$script:addBad[$m.ToLower()] = $true');
    expect(sc).toContain('if ($script:addBad.ContainsKey($m.ToLower()))');
  });
  test('되돌리기: 직접 받은 것을 뺐고 그룹으로도 받고 있으면 직접 것을 다시 넣음', async () => {
    const skus = [{ skuId: 'A1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' }];
    const a = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1' }], licenseAssignmentStates: [{ skuId: 'A1' }, { skuId: 'A1', assignedByGroup: 'g' }], usageLocation: 'KR' });
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: '김하나', assignedLicenses: [{ skuId: 'A1' }], usageLocation: 'KR' } } });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: '없음' })], dir: [a], skus }));
    const r = await applySaPlan(depsOf(f), plan, { resetPassword: false });
    // 그룹으로도 받고 있는 상태를 흉내: 목록에는 남고 직접 것은 없음
    Object.assign(f.users[a.id], { assignedLicenses: [{ skuId: 'A1' }], licenseAssignmentStates: [{ skuId: 'A1', assignedByGroup: 'g' }] });
    const before = f.calls.length;
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: true });
    expect(f.calls.slice(before).some((c) => /assignLicense/.test(c))).toBe(true);
  });
});

describe("1.92.0 '추가 그룹' 칸(여러 그룹 넣기)", () => {
  const sec21 = grp('2학년 1반');
  const old11 = grp('1학년 1반');
  const club = grp('방송반', { mail: `club@${D}`, mailEnabled: true, securityEnabled: false });
  const sci = grp('과학 동아리', { mail: `sci@${D}`, mailEnabled: true, securityEnabled: false });
  const a = acct(up(26, '10101'), '김하나');
  const other = acct(up(26, '10102'), '다른');
  test('양식 머리글에 추가 그룹 칸이 있고 학생 명단으로 알아봄', () => {
    expect(UPLOAD_HEADERS).toContain('추가 그룹');
    expect(UPLOAD_HELP.join(' ')).toContain('추가 그룹');
  });
  test('쉼표로 여러 그룹: 반 그룹에 더해 각 그룹에 넣기만(그 그룹의 다른 회원은 빼지 않음)', () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': `club@${D}, 과학 동아리` })],
        dir: [a, other],
        allGroups: [sec21, old11, club, sci],
        groupOf: { '2-1': sec21, '1-1': old11 },
        members: { [sec21.id]: [], [old11.id]: [mem(a)], [club.id]: [mem(other)], [sci.id]: [] }
      })
    );
    const of = (id: string): ISaPlan['groups'][number] | undefined => p.groups.find((g) => g.groupId === id);
    expect(of(sec21.id)?.add.length).toBe(1);
    expect(of(club.id)?.add.length).toBe(1);
    expect(of(club.id)?.remove.length).toBe(0);
    expect(of(sci.id)?.add.length).toBe(1);
    expect(p.students[0].extraGroups).toEqual([`club@${D}`, `sci@${D}`]);
    expect(p.columnIssues).toEqual([]);
  });
  test('세미콜론·줄바꿈도 나눔, 같은 그룹 두 번은 한 번만', () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': `club@${D};club\n과학 동아리` })],
        dir: [a],
        allGroups: [sec21, club, sci],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [mem(a)], [club.id]: [], [sci.id]: [] }
      })
    );
    expect(p.groups.find((g) => g.groupId === club.id)?.add.length).toBe(1);
    expect(p.students[0].extraGroups).toEqual([`club@${D}`, `sci@${D}`]);
  });
  test('못 찾은 추가 그룹은 알림만, 반 그룹은 그대로 바꿈', () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': '없는그룹' })],
        dir: [a],
        allGroups: [sec21, old11],
        groupOf: { '2-1': sec21, '1-1': old11 },
        members: { [sec21.id]: [], [old11.id]: [mem(a)] }
      })
    );
    expect(p.columnIssues[0].kind).toBe('extra');
    expect(p.columnIssues[0].text).toContain('없는그룹');
    expect(p.groups.find((g) => g.groupId === sec21.id)?.add.length).toBe(1);
  });
  test("'반 그룹' 칸을 못 알아본 학생은 추가 그룹에도 넣지 않음", () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '없는반', '추가 그룹': `club@${D}` })],
        dir: [a],
        allGroups: [sec21, club],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [], [club.id]: [] }
      })
    );
    expect(p.groups.some((g) => g.add.some((x) => x.userId === a.id))).toBe(false);
  });
  test('이미 그 그룹에 있으면 넣을 것 없음', () => {
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': `club@${D}` })],
        dir: [a],
        allGroups: [sec21, club],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [mem(a)], [club.id]: [mem(a)] }
      })
    );
    expect(p.groups.find((g) => g.groupId === club.id)).toBeUndefined();
  });
  test("'반 그룹' 칸은 반 그룹에서만, '추가 그룹' 칸은 학교 전체 그룹에서 찾음", () => {
    const team = grp('2학년 1반', { id: 'g-team', mail: `team21@${D}`, mailEnabled: true, groupTypes: ['Unified'] });
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '반 그룹': '2학년 1반', '추가 그룹': `club@${D}` })],
        dir: [a],
        allGroups: [sec21],
        extraGroups: [sec21, team, club],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [], [club.id]: [], [team.id]: [] }
      })
    );
    expect(p.columnIssues).toEqual([]);
    expect(p.groups.find((g) => g.groupId === sec21.id)?.add.length).toBe(1);
    expect(p.groups.find((g) => g.groupId === club.id)?.add.length).toBe(1);
  });
  test("새 계정도 '반 그룹' 칸을 못 알아보면 추가 그룹에 넣지 않음", () => {
    const p = buildPlan(input({ list: [ny(1, 1, 1, '새학생', { '반 그룹': '없는반', '추가 그룹': `club@${D}` })], allGroups: [club], members: { [club.id]: [] } }));
    expect(p.groups.find((g) => g.groupId === club.id)).toBeUndefined();
  });
  test('추가 그룹이 보안 그룹이면 알림(넣기는 함)', () => {
    const staff = grp('교직원 보안');
    const p = buildPlan(
      input({
        list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '추가 그룹': '교직원 보안' })],
        dir: [a],
        allGroups: [sec21, staff],
        groupOf: { '2-1': sec21 },
        members: { [sec21.id]: [mem(a)], [staff.id]: [] }
      })
    );
    expect(p.columnIssues[0].text).toContain('보안 그룹');
    expect(p.groups.find((g) => g.groupId === staff.id)?.add.length).toBe(1);
  });
});

describe('1.93.0 계정 정보 칸(성·이름·표시 이름·직함·부서·사무실·사무실 전화)', () => {
  test('양식에 일곱 칸이 있고 학생 명단으로 알아봄', () => {
    ['성', '이름(성 빼고)', '표시 이름', '직함', '부서', '사무실', '사무실 전화'].forEach((h) => expect(UPLOAD_HEADERS).toContain(h));
    expect(detectKind(withRosterName([UPLOAD_HEADERS.slice()]))).toBe('student');
  });
  test('그대로인 학생: 적은 칸 중 다른 값만 바꾸기, 표시 이름·부서도', () => {
    const a = acct(up(27, '20101'), '20101 김하나', { department: '2학년 1반', jobTitle: '학생' } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 성: '김', '이름(성 빼고)': '하나', '표시 이름': '김하나', 직함: '학생', 부서: '방송부', '사무실 전화': '123' })], dir: [a] }));
    expect(p.students[0].action).toBe('keep');
    expect(p.profiles).toHaveLength(1);
    expect(p.profiles![0].after).toEqual({ surname: '김', givenName: '하나', displayName: '김하나', department: '방송부', businessPhones: '123' });
    expect(p.profiles![0].before.department).toBe('2학년 1반');
  });
  test('주소 바꾸는 학생: 표시 이름·부서는 주소 바꾸기에서, 나머지는 계정 정보로', () => {
    const a = acct(up(26, '10101'), '10101 김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '표시 이름': '김하나(2-1)', 부서: '학생회', 성: '김' })], dir: [a] }));
    expect(p.students[0].action).toBe('rename');
    expect(p.students[0].toDisplay).toBe('김하나(2-1)');
    expect(p.profiles![0].after).toEqual({ surname: '김' });
    const it = itemsOf(p).find((x) => x.kind === 'rename');
    expect(it?.after?.department).toBe('학생회');
  });
  test('너무 긴 칸은 알림하고 그 칸만 뺌', () => {
    const a = acct(up(27, '20101'), '20101 김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 성: 'x'.repeat(65), 직함: '반장' })], dir: [a] }));
    expect(p.columnIssues[0].kind).toBe('profile');
    expect(p.profiles![0].after).toEqual({ jobTitle: '반장' });
  });
  test('새 계정은 적은 값으로 만듦(비우면 학생·반 부서)', () => {
    const b = createBody({ toUpn: '27_10101@d', toDisplay: '김새', grade: 1, cls: 1, profile: { surname: '김', givenName: '새', jobTitle: '반장', businessPhones: '1' } }, 'Pw!12345', 'KR');
    expect(b).toMatchObject({ surname: '김', givenName: '새', jobTitle: '반장', department: '1학년 1반', businessPhones: ['1'] });
    expect(createBody({ toUpn: '27_10101@d', toDisplay: '새', grade: 1, cls: 1 }, 'Pw!12345', 'KR')).toMatchObject({ jobTitle: '학생' });
  });
  test('바꾸고 되돌리면 원래 값, 그사이 누가 고친 칸은 그대로', async () => {
    const a = acct(up(27, '20101'), '20101 김하나', { department: '2학년 1반' });
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: a.displayName, department: '2학년 1반', createdDateTime: '2026-03-01T00:00:00Z' } }, members: {} });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 성: '김', 부서: '방송부' })], dir: [a] }));
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'profile')?.status).toBe('done');
    expect(f.users[a.id]).toMatchObject({ surname: '김', department: '방송부' });
    f.users[a.id].department = '학생회';
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: false });
    expect(f.users[a.id].surname).toBeUndefined();
    expect(f.users[a.id].department).toBe('학생회');
  });
  test('미리 본 뒤 누가 고친 칸은 바꾸지 않음', async () => {
    const a = acct(up(27, '20101'), '20101 김하나', { department: '2학년 1반' });
    const f = mkFake({ users: { [a.id]: { userPrincipalName: a.userPrincipalName, displayName: a.displayName, department: '2학년 1반', createdDateTime: '2026-03-01T00:00:00Z' } }, members: {} });
    const plan = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 부서: '방송부' })], dir: [a] }));
    f.users[a.id].department = '학생회';
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    const it = r.items.find((x) => x.kind === 'profile');
    expect(it?.status).toBe('skipped');
    expect(f.users[a.id].department).toBe('학생회');
  });
});

describe('1.93.0 검토 1회차: 계정 정보 칸 예외', () => {
  test("'-'는 지우기(표시 이름은 무시)", () => {
    const a = acct(up(27, '20101'), '20101 김하나', { jobTitle: '반장', officeLocation: '3층' } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 직함: '-', 사무실: '없음', '표시 이름': '-' })], dir: [a] }));
    expect(p.profiles![0].after).toEqual({ jobTitle: '', officeLocation: '' });
    expect(profileBody(p.profiles![0].after)).toEqual({ jobTitle: null, officeLocation: null });
  });
  test('표시 이름에 명단 이름이 없으면 알리고 바꾸지 않음(학번·괄호는 괜찮음)', () => {
    const a = acct(up(27, '20101'), '20101 김하나');
    const bad = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '표시 이름': '김하나 학생' })], dir: [a] }));
    expect(bad.columnIssues.some((x) => x.kind === 'profile' && /표시 이름/.test(x.text))).toBe(true);
    expect(bad.profiles || []).toHaveLength(0);
    const ok = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '표시 이름': '20101 김하나(방송부)' })], dir: [a] }));
    expect(ok.profiles![0].after.displayName).toBe('20101 김하나(방송부)');
  });
  test('주소 바꾸는 학생의 부서 칸이 옛 반 그대로면 새 반으로', () => {
    const a = acct(up(26, '10101'), '10101 김하나', { department: '1학년 1반' } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 부서: '1학년 1반' })], dir: [a] }));
    expect(p.students[0].action).toBe('rename');
    expect(itemsOf(p).find((x) => x.kind === 'rename')?.after?.department).toBe('2학년 1반');
  });
  test('사무실 전화가 여러 개인 계정은 전화 칸을 바꾸지 않고 알림', () => {
    const a = acct(up(27, '20101'), '20101 김하나', { businessPhones: ['111', '222'] } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '사무실 전화': '333', 직함: '반장' })], dir: [a] }));
    expect(p.profiles![0].after).toEqual({ jobTitle: '반장' });
    expect(p.columnIssues.some((x) => /사무실 전화 번호가 2개/.test(x.text))).toBe(true);
  });
  test('동기화 계정은 계정 정보 칸을 바꾸지 않고 알림', () => {
    const a = acct(up(27, '20101'), '20101 김하나', { onPremisesSyncEnabled: true } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 직함: '반장' })], dir: [a] }));
    expect(p.profiles || []).toHaveLength(0);
    expect(p.columnIssues.some((x) => x.kind === 'profile' && /동기화/.test(x.text))).toBe(true);
  });
  test('성·이름 나누기: 두 글자 성, 4글자 이름', () => {
    expect(splitKoreanName('김민준')).toEqual({ surname: '김', givenName: '민준' });
    expect(splitKoreanName('이 산')).toEqual({ surname: '이', givenName: '산' });
    expect(splitKoreanName('남궁민수')).toEqual({ surname: '남궁', givenName: '민수' });
    expect(splitKoreanName('황보람')).toEqual({ surname: '황', givenName: '보람' });
    expect(splitKoreanName('제갈민')).toEqual({ surname: '제갈', givenName: '민' });
    expect(splitKoreanName('선우진')).toEqual({ surname: '선', givenName: '우진' });
    expect(splitKoreanName('김수한무')).toEqual({ surname: '', givenName: '' });
    expect(splitKoreanName('John')).toEqual({ surname: '', givenName: '' });
  });
  test('새 계정: 성·이름 칸을 비우면 명단 이름으로 나눠 채움, 적은 값이 먼저', () => {
    expect(createBody({ toUpn: '27_10101@d', toDisplay: '새', grade: 1, cls: 1, name: '남궁민수' }, 'Pw!12345', 'KR')).toMatchObject({ surname: '남궁', givenName: '민수' });
    const b = createBody({ toUpn: '27_10101@d', toDisplay: '새', grade: 1, cls: 1, name: '김민준', profile: { givenName: '민' } }, 'Pw!12345', 'KR');
    expect(b.givenName).toBe('민');
    expect(b.surname).toBeUndefined();
  });
});

describe('1.93.0 검토 2회차', () => {
  test('표시 이름에 학번만 적으면 바꾸지 않음', () => {
    const a = acct(up(27, '20101'), '20101 김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '표시 이름': '20101' })], dir: [a] }));
    expect(p.profiles || []).toHaveLength(0);
    expect(p.columnIssues.some((x) => /표시 이름/.test(x.text))).toBe(true);
  });
  test('주소 바꾸는 학생의 표시 이름 칸이 옛 표시 이름 그대로면 새 학번 표시 이름으로', () => {
    const a = acct(up(26, '10101'), '10101 김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, '표시 이름': '10101 김하나' })], dir: [a] }));
    expect(p.students[0].action).toBe('rename');
    expect(p.students[0].toDisplay).not.toBe('10101 김하나');
  });
  test('지금 값과 공백만 다른 칸은 바뀜으로 보지 않음', () => {
    const a = acct(up(27, '20101'), '20101 김하나', { officeLocation: '본관  3층' } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 사무실: '본관 3층' })], dir: [a] }));
    expect(p.profiles || []).toHaveLength(0);
  });
  test('동기화 계정도 지금 값 그대로면 알리지 않음', () => {
    const a = acct(up(27, '20101'), '20101 김하나', { onPremisesSyncEnabled: true, jobTitle: '학생' } as never);
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 직함: '학생' })], dir: [a] }));
    expect(p.columnIssues.filter((x) => x.kind === 'profile')).toHaveLength(0);
  });
});


describe('1.94.0 학생 양식: 이름 칸 없이 성·이름·표시 이름, 새 계정 칸, 일부 학생 명단', () => {
  const H = ['학년', '반', '번호', '성', '이름(성 빼고)', '표시 이름', '새 계정', '지난 학번', '지난 계정'];
  const read = (rows: string[][]): INyStudent[] => readStudents(withRosterName([H, ...rows])).list;
  test('학생 이름 만들기: 한글 성·이름, 표시 이름의 [ ]·학번 빼기', () => {
    expect(rosterNameOf('김', '민준', '')).toBe('김민준');
    expect(rosterNameOf('[1학년 1반]', '강민규', '[1학년 1반 1번]강민규')).toBe('강민규');
    expect(rosterNameOf('', '', '20305 김하나')).toBe('김하나');
    expect(rosterNameOf('', '', '1학년 1반 1번 강민규')).toBe('강민규');
    expect(rosterNameOf('Smith', 'John', '')).toBe('John');
  });
  test("예전 양식('이름' 칸 있음)은 그대로 둠", () => {
    const rows = [['학년', '반', '번호', '이름', '표시 이름'], ['1', '1', '1', '김가', '김나']];
    expect(withRosterName(rows)).toEqual(rows);
  });
  test('표시 이름이 [반 번호]이름 모양인 학교도 지난 계정으로 찾음', () => {
    const a = acct(up(27, '10101'), '[1학년 1반 1번]강민규', { surname: '[1학년 1반]', givenName: '강민규' } as never);
    const l = read([['1', '1', '1', '[1학년 1반]', '강민규', '[1학년 1반 1번]강민규', a.userPrincipalName, '10101', a.userPrincipalName]]);
    expect(l[0].name).toBe('강민규');
    const p = buildPlan(input({ list: l, dir: [a] }));
    expect(p.students[0].action).toBe('keep');
    expect(p.profiles || []).toHaveLength(0);
  });
  test("'새 계정' 칸: 지금 주소면 그대로, 다른 주소면 그 주소로, 아이디만 적으면 도메인을 붙임", () => {
    const a = acct(up(26, '10101'), '김하나');
    const keep = buildPlan(input({ list: read([['2', '1', '1', '김', '하나', '', a.userPrincipalName, '', a.userPrincipalName]]), dir: [a] }));
    expect(keep.students[0].action).toBe('keep');
    const mv = buildPlan(input({ list: read([['2', '1', '1', '김', '하나', '', '20101', '', a.userPrincipalName]]), dir: [a] }));
    expect(mv.students[0].action).toBe('rename');
    expect(mv.students[0].toUpn).toBe(`20101@${D}`);
    const neu = buildPlan(input({ list: read([['1', '1', '2', '이', '신입', '', `27_10199@${D}`, '', '']]), dir: [a] }));
    expect(neu.students[0].action).toBe('create');
    expect(neu.students[0].toUpn).toBe(`27_10199@${D}`);
  });
  test("'새 계정' 칸이 학생 계정 모양이 아니거나 다른 도메인이면 막음", () => {
    expect(newMailProblem(`minjun@${D}`, D)).toMatch(/학생 계정 모양/);
    expect(newMailProblem('27_10101@other.kr', D)).toMatch(/도메인/);
    expect(newMailProblem(`27_10101@${D}`, D)).toBe('');
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: read([['2', '1', '1', '김', '하나', '', 'kim', '', a.userPrincipalName]]), dir: [a] }));
    expect(p.students[0].action).toBe('conflict');
  });
  test('일부 학생 명단: 명단에 없는 학생은 반 그룹에서 빼지 않고 졸업·전출 목록도 없음', () => {
    const a = acct(up(27, '10101'), '김하나');
    const b = acct(up(27, '10102'), '이둘');
    const g = grp('1학년 1반');
    const base = { list: read([['1', '1', '1', '김', '하나', '', a.userPrincipalName, '', a.userPrincipalName]]), dir: [a, b], groupOf: { '1-1': g }, members: { [g.id]: [mem(a), mem(b)] }, current: [{ grade: 1, cls: 1, num: 2, name: '이둘', email: b.userPrincipalName }] as never };
    const full = buildPlan(input(base));
    expect(full.groups.some((x) => x.remove.some((m) => m.userId === b.id))).toBe(true);
    const part = buildPlan(input({ ...base, partial: true }));
    expect(part.groups.some((x) => x.remove.some((m) => m.userId === b.id))).toBe(false);
    expect(part.leaving).toEqual([]);
  });
  test('그룹 사람 읽기: 그룹 속 그룹까지, 사람만', async () => {
    const call = (async (_m: string, p: string) => {
      expect(p).toContain('/groups/g1/transitiveMembers');
      return { value: [{ id: 'u1', '@odata.type': '#microsoft.graph.user' }, { id: 'g2', '@odata.type': '#microsoft.graph.group' }, { id: 'u2' }] };
    }) as never;
    expect(await loadGroupUserIds(call, 'g1')).toEqual({ u1: true, u2: true });
  });
});

describe('1.94.0 검토 1회차: 반이 바뀐 학생의 표시 이름·성·부서', () => {
  const H = ['학년', '반', '번호', '성', '이름(성 빼고)', '표시 이름', '새 계정', '지난 학번', '지난 계정'];
  const read = (rows: string[][]): INyStudent[] => readStudents(withRosterName([H, ...rows])).list;
  test('reclassText: 띄어쓰기 모양을 지키며 학년·반·번호를 바꿈', () => {
    expect(reclassText('[1학년 1반 1번]강민규', 2, 3, 5)).toBe('[2학년 3반 5번]강민규');
    expect(reclassText('[1학년 1반]', 2, 3, 5)).toBe('[2학년 3반]');
    expect(reclassText('1학년1반1번 강민규', 2, 10, 12)).toBe('2학년10반12번 강민규');
    expect(reclassText('강민규', 2, 3, 5)).toBe('강민규');
  });
  test('주소를 그대로 둔 학생도 [반 번호] 표시 이름·성·반 부서를 새 반으로', () => {
    const a = acct(up(26, '10101'), '[1학년 1반 1번]강민규', { surname: '[1학년 1반]', givenName: '강민규', department: '1학년 1반' } as never);
    const p = buildPlan(input({ list: read([['2', '3', '5', '[1학년 1반]', '강민규', '[1학년 1반 1번]강민규', a.userPrincipalName, '10101', a.userPrincipalName]]), dir: [a] }));
    expect(p.students[0].action).toBe('keep');
    expect(p.profiles![0].after).toEqual({ displayName: '[2학년 3반 5번]강민규', surname: '[2학년 3반]', department: '2학년 3반' });
  });
  test('주소를 바꾸는 학생은 새 표시 이름에도 새 반이 들어감', () => {
    const a = acct(up(26, '10101'), '[1학년 1반 1번]강민규', { surname: '[1학년 1반]', givenName: '강민규' } as never);
    const p = buildPlan(input({ list: read([['2', '3', '5', '[1학년 1반]', '강민규', '[1학년 1반 1번]강민규', '', '10101', a.userPrincipalName]]), dir: [a] }));
    expect(p.students[0].action).toBe('rename');
    expect(p.students[0].toDisplay).toBe('[2학년 3반 5번]강민규');
    expect(p.profiles![0].after).toEqual({ surname: '[2학년 3반]' });
  });
  test('주소를 그대로 두면 표시 이름 속 학번도 그대로(주소와 맞게), 알림', () => {
    const a = acct(up(26, '10101'), '10101 김하나');
    const p = buildPlan(input({ list: read([['2', '3', '5', '', '', '10101 김하나', a.userPrincipalName, '10101', a.userPrincipalName]]), dir: [a] }));
    expect((p.profiles || []).some((x) => 'displayName' in x.after)).toBe(false);
    expect(p.students[0].why).toMatch(/주소를 그대로 둡니다/);
  });
  test('직접 고쳐 적은 값은 그대로 씀, 수식 글자는 막음', () => {
    const a = acct(up(26, '10101'), '[1학년 1반 1번]강민규', { surname: '[1학년 1반]' } as never);
    const p = buildPlan(input({ list: read([['2', '3', '5', '=A1', '강민규', '[2학년 3반 5번]강민규(반장)', a.userPrincipalName, '10101', a.userPrincipalName]]), dir: [a] }));
    expect(p.profiles![0].after.displayName).toBe('[2학년 3반 5번]강민규(반장)');
    expect(p.columnIssues.some((x) => /수식/.test(x.text))).toBe(true);
  });
  test("'새 계정' 학번이 학년·반·번호와 다르면 알림만", () => {
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: read([['2', '3', '5', '김', '하나', '', `27_20399@${D}`, '', a.userPrincipalName]]), dir: [a] }));
    expect(p.students[0].action).toBe('rename');
    expect(p.students[0].why).toMatch(/학번이/);
  });
  test('학생 이름: 표시 이름의 구분 숫자(김민준2)를 지킴, 이름 칸에 전체 이름이 든 계정', () => {
    expect(rosterNameOf('김', '민준', '20305 김민준2')).toBe('김민준2');
    expect(rosterNameOf('강', '강민규', '')).toBe('강민규');
  });
});

describe('1.94.0 검토 1회차: 일부 학생 명단으로 다른 학년 반으로 옮김', () => {
  test('옛 반 그룹(명단에 없는 학년)에서도 그 학생만 뺌', () => {
    const a = acct(up(26, '10101'), '김하나');
    const b = acct(up(26, '10102'), '이둘');
    const g11 = grp('1학년 1반');
    const g21 = grp('2학년 1반');
    const p = buildPlan(input({ partial: true, list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName })], dir: [a, b], groupOf: { '1-1': g11, '2-1': g21 }, members: { [g11.id]: [mem(a), mem(b)], [g21.id]: [] } }));
    const old = p.groups.find((x) => x.groupId === g11.id);
    expect(old && old.remove.map((m) => m.userId)).toEqual([a.id]);
    expect(p.groups.find((x) => x.groupId === g21.id)!.add.map((m) => m.userId)).toEqual([a.id]);
  });
});

describe('1.94.0 검토 2회차', () => {
  const H = ['학년', '반', '번호', '성', '이름(성 빼고)', '표시 이름', '새 계정', '지난 학번', '지난 계정'];
  const read = (rows: string[][]): INyStudent[] => readStudents(withRosterName([H, ...rows])).list;
  test('[학년 반 번호]이름 학교: 형식을 알아보고 새 계정도 그 모양(성 [N학년 N반])', () => {
    const a = acct(up(26, '10101'), '[1학년 1반 1번]강민규');
    expect(guessNameFormat([a])).toBe('className');
    expect(displayNameOf('className', '10203', '김새')).toBe('[1학년 2반 3번]김새');
    const p = buildPlan(input({ nameFormat: 'className', list: read([['1', '2', '3', '', '김새', '', '', '', '']]), dir: [a] }));
    expect(p.students[0].action).toBe('create');
    expect(p.students[0].toDisplay).toBe('[1학년 2반 3번]김새');
    expect(p.students[0].profile).toMatchObject({ surname: '[1학년 2반]', givenName: '김새' });
  });
  test('표시 이름의 (전출)·(휴학) 표시는 학생 이름에 남김', () => {
    expect(rosterNameOf('', '', '[1학년 1반 1번]강민규(전출)')).toBe('강민규(전출)');
  });
  test('받은 명단: 주소를 그대로 둔 학생은 표시 이름의 반으로, 앞자리가 달라도 반 그룹에 있으면 양식에 넣음', () => {
    const g23 = grp('2학년 3반');
    const old = acct(up(26, '10101'), '[2학년 3반 5번]강민규');
    const n1 = acct(up(27, '10101'), '[1학년 1반 1번]새내기');
    const n2 = acct(up(27, '10102'), '[1학년 1반 2번]새둘');
    const l = accountList([old, n1, n2], [g23], { [g23.id]: [{ id: old.id }] }, [], D);
    expect(l.uploadPrefix).toBe('27');
    const r = l.upload.find((x) => x[5] === '[2학년 3반 5번]강민규');
    expect(r && r[7]).toBe('20305');
    expect(r && r[17]).toContain('지금 2학년 3반 5번');
  });
});

describe('1.94.1 그룹으로 받은 라이선스는 학생 양식 참고 칸에', () => {
  const g11 = grp('1학년 1반');
  const skus = [
    { skuId: 'A1', skuPartNumber: 'STANDARDWOFFPACK_STUDENT' },
    { skuId: 'FF', skuPartNumber: 'FLOW_FREE' }
  ];
  const rowOf = (states: { skuId: string; assignedByGroup?: string }[]): string[] => {
    const a: IDirStudent = {
      ...acct(up(26, '10101'), '[1학년 1반 1번]김하나'),
      accountEnabled: true,
      assignedLicenses: Array.from(new Set(states.map((x) => x.skuId))).map((skuId) => ({ skuId })),
      licenseAssignmentStates: states
    };
    return accountList([a], [g11], {}, skus, D).upload[0];
  };
  test('그룹으로만 받은 것은 라이선스 칸을 비우고 참고 칸에 적음', () => {
    const r = rowOf([{ skuId: 'A1', assignedByGroup: 'lg' }, { skuId: 'FF', assignedByGroup: 'lg' }]);
    expect(r[11]).toBe('');
    expect(r[17]).toContain('그룹으로 받은 라이선스');
  });
  test('직접 받은 것은 라이선스 칸에, 직접+그룹이면 직접으로 봄', () => {
    const r = rowOf([{ skuId: 'A1' }, { skuId: 'A1', assignedByGroup: 'lg' }, { skuId: 'FF', assignedByGroup: 'lg' }]);
    expect(r[11]).toBe('Office 365 A1 (학생)');
    expect(r[17]).toContain('그룹으로 받은 라이선스');
  });
  test('직접 받은 것만 적은 칸을 올리면 그룹으로 받은 것은 알림 없이 그대로', () => {
    const L = [
      { skuId: 'A1-ID', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 100, consumed: 90 },
      { skuId: 'A3-ID', skuPartNumber: 'M365EDU_A3_STUDENT', enabled: 10, consumed: 10 }
    ];
    const st = (extra: Partial<IDirStudent>): IDirStudent => acct(up(26, '10101'), '김하나', { usageLocation: 'KR', ...extra });
    const planOf = (lic: string, a: IDirStudent): ISaPlan => buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: lic })], dir: [a], skus: L }));
    const p = planOf('Office 365 A1 (학생)', st({ assignedLicenses: [{ skuId: 'A1-ID' }, { skuId: 'A3-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID' }, { skuId: 'A3-ID', assignedByGroup: 'g1' }] }));
    expect(p.licenses).toEqual([]);
    expect(p.columnIssues.filter((x) => x.kind === 'license')).toEqual([]);
  });
});

describe('1.94.1 검토 1회차: 그룹 라이선스 알림·기본값', () => {
  const A1 = { skuId: 'A1-ID', skuPartNumber: 'STANDARDWOFFPACK_STUDENT', enabled: 100, consumed: 90 };
  const A3 = { skuId: 'A3-ID', skuPartNumber: 'M365EDU_A3_STUDENT', enabled: 10, consumed: 10 };
  const skus = [A1, A3];
  const planOf = (lic: string, a: IDirStudent): ISaPlan => buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 라이선스: lic })], dir: [a], skus }));
  const both = (): IDirStudent =>
    acct(up(26, '10101'), '김하나', { usageLocation: 'KR', assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: 'lg' }] });
  test('칸을 고쳐 다른 라이선스를 넣으면 그룹 라이선스가 남는다고 알림', () => {
    const p = planOf('Microsoft 365 A3 (학생)', both());
    expect(p.licenses[0].add).toEqual(['A3-ID']);
    expect(p.columnIssues.some((x) => x.kind === 'license' && x.text.includes('그룹으로 받은'))).toBe(true);
  });
  test('직접+그룹 둘 다 받은 학생에게 없음: 직접만 회수, 알림 없음', () => {
    const a = acct(up(26, '10101'), '김하나', { usageLocation: 'KR', assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID' }, { skuId: 'A1-ID', assignedByGroup: 'lg' }] });
    const p = planOf('없음', a);
    expect(p.licenses[0].remove).toEqual(['A1-ID']);
    expect(p.columnIssues.filter((x) => x.kind === 'license')).toEqual([]);
  });
  test('상태 줄이 없는 라이선스는 직접으로 보고 칸에서 지우면 회수(양식과 같은 기준)', () => {
    const a = acct(up(26, '10101'), '김하나', { usageLocation: 'KR', assignedLicenses: [{ skuId: 'A1-ID' }, { skuId: 'A3-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: 'lg' }] });
    expect(planOf('Office 365 A1 (학생)', a).licenses[0].remove).toEqual(['A3-ID']);
  });
  test('그룹으로 주는 학교 알아보기', () => {
    const g = (i: number): IDirStudent => acct(up(26, `1010${i}`), 'x', { assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: 'lg' }] });
    const d = (i: number): IDirStudent => acct(up(26, `1020${i}`), 'x', { assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID' }] });
    expect(groupLicensedSchool([g(1), g(2), d(1)])).toBe(true);
    expect(groupLicensedSchool([g(1), d(1), d(2)])).toBe(false);
    expect(groupLicensedSchool([acct(up(26, '10101'), 'x')])).toBe(false);
  });
  test('계정 자세히 시트는 그룹 라이선스에 (그룹)을 붙이고, 받은 학생 수를 셈', () => {
    const a: IDirStudent = { ...acct(up(26, '10101'), '[1학년 1반 1번]김하나'), accountEnabled: true, assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: 'lg' }] };
    const l = accountList([a], [grp('1학년 1반')], {}, skus, D);
    expect(l.rows[0][9]).toBe('Office 365 A1 (학생)(그룹)');
    expect(l.uploadGroupLic).toBe(1);
    expect(l.upload[0][17].indexOf('그룹으로 받은 라이선스')).toBe(0);
  });
  describe('groupLicenseNotes', () => {
    const lg = grp('1학년 1반', { assignedLicenses: [{ skuId: 'A1-ID' }] });
    const ng = grp('2학년 1반');
    const a = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: lg.id }] });
    const mk = (groups: ISaGroup[], groupOf: { [k: string]: ISaGroup }): ISaPlan =>
      buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(1, 1, 1, '새')], dir: [a], allGroups: groups, groupOf, members: { [lg.id]: [mem(a)], [ng.id]: [] } }));
    test('라이선스 주는 옛 반 그룹에서 빠지고 새 반 그룹은 안 주면 알림', () => {
      const p = mk([lg, ng], { '1-1': lg, '2-1': ng });
      const t = groupLicenseNotes(p, [a], [lg, ng]);
      expect(t.length).toBe(1);
      expect(t[0]).toContain('회수');
    });
    test('새 반 그룹도 같은 라이선스를 주면 알림 없음', () => {
      const ng2 = grp('2학년 1반', { assignedLicenses: [{ skuId: 'A1-ID' }] });
      const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName }), ny(1, 1, 1, '새')], dir: [a], allGroups: [lg, ng2], groupOf: { '1-1': lg, '2-1': ng2 }, members: { [lg.id]: [mem(a)], [ng2.id]: [] } }));
      expect(groupLicenseNotes(p, [a], [lg, ng2])).toEqual([]);
    });
    test('라이선스 주는 그룹이 하나도 없으면 알림 없음', () => {
      const p = mk([grp('1학년 1반'), ng], { '1-1': grp('1학년 1반'), '2-1': ng });
      expect(groupLicenseNotes(p, [a], [grp('1학년 1반'), ng])).toEqual([]);
    });
    test('넣지 않음으로 만드는 새 계정이 라이선스 그룹에 안 들어가면 알림, 라이선스를 고르면 없음', () => {
      const p = buildPlan(input({ list: [ny(1, 1, 5, '새사람')], dir: [], allGroups: [lg, ng], groupOf: { '1-1': ng }, members: { [ng.id]: [] } }));
      expect(p.students[0].action).toBe('create');
      expect(groupLicenseNotes(p, [a], [lg, ng]).some((x) => x.includes('새 계정 1명') && x.includes("'1학년 1반'"))).toBe(true);
      expect(groupLicenseNotes(p, [a], [lg, ng], 'A1-ID')).toEqual([]);
    });
    test('학생이 받지 않는 라이선스 그룹(선생님 그룹)은 세지 않음', () => {
      const tg = grp('교직원', { assignedLicenses: [{ skuId: 'T-ID' }] });
      const p = buildPlan(input({ list: [ny(1, 1, 5, '새사람')], dir: [], allGroups: [tg, ng], groupOf: { '1-1': ng }, members: { [ng.id]: [] } }));
      expect(groupLicenseNotes(p, [a], [tg, ng])).toEqual([]);
    });
    test('동적 라이선스 그룹이면 추가 그룹 안내 대신 규칙 안내', () => {
      const dg = grp('학생 전체', { assignedLicenses: [{ skuId: 'A1-ID' }], groupTypes: ['DynamicMembership'], membershipRule: '(user.userPrincipalName -startsWith "26_")' });
      const b = acct(up(26, '10102'), '이둘', { assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: dg.id }] });
      const p = buildPlan(input({ list: [ny(1, 1, 5, '새사람'), ny(2, 1, 2, '이둘', { 지난계정: b.userPrincipalName })], dir: [b], allGroups: [dg, ng], groupOf: { '1-1': ng }, members: { [ng.id]: [] } }));
      const t = groupLicenseNotes(p, [b], [dg, ng]);
      expect(t.some((x) => x.includes('추가 그룹'))).toBe(false);
      expect(t.some((x) => x.includes('규칙에 맞으면'))).toBe(true);
      expect(t.some((x) => x.includes('규칙이 주소'))).toBe(true);
    });
    test('이미 다른 라이선스 그룹 회원이면(반영 늦음) 회수 알림 없음', () => {
      const ng2 = grp('2학년 1반', { assignedLicenses: [{ skuId: 'A1-ID' }] });
      const b = acct(up(26, '10101'), '김하나', { assignedLicenses: [{ skuId: 'A1-ID' }], licenseAssignmentStates: [{ skuId: 'A1-ID', assignedByGroup: lg.id }, { skuId: 'X', assignedByGroup: ng2.id }] });
      const members = { [lg.id]: [mem(b)], [ng2.id]: [mem(b)] };
      const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: b.userPrincipalName }), ny(1, 1, 1, '새')], dir: [b], allGroups: [lg, ng2], groupOf: { '1-1': lg, '2-1': ng2 }, members }));
      expect(groupLicenseNotes(p, [b], [lg, ng2], 'A1-ID', members)).toEqual([]);
    });
  });
});

describe('1.96.0 학생 관리자(매니저) 칸', () => {
  const T = 'teacher@' + D;
  const T2 = 'teacher2@' + D;
  const people = (): ISaPerson[] => [
    { id: 't1', mail: T, userPrincipalName: T },
    { id: 't2', mail: T2, userPrincipalName: T2 },
    { id: 'u-' + up(26, '10101'), userPrincipalName: up(26, '10101') }
  ];
  const setup = (over: Partial<ISaPlanInput> = {}, rawA: { [k: string]: string } = { '관리자(매니저)': T2 }): { f: IFake; plan: ISaPlan; a: IDirStudent; b: IDirStudent } => {
    const a = acct(up(26, '10101'), '김하나', { manager: { id: 't1', mail: T } });
    const b = acct(up(26, '10201'), '이둘', { manager: { id: 't1', mail: T } });
    const f = mkFake({
      users: {
        [a.id]: { userPrincipalName: a.userPrincipalName, displayName: a.displayName, manager: { id: 't1', mail: T }, createdDateTime: '2026-03-01T00:00:00Z' },
        [b.id]: { userPrincipalName: b.userPrincipalName, displayName: b.displayName, manager: { id: 't1', mail: T }, createdDateTime: '2026-03-01T00:00:00Z' },
        t1: { userPrincipalName: T, displayName: '담임' },
        t2: { userPrincipalName: T2, displayName: '부담임' }
      }
    });
    const plan = buildPlan(
      input({
        list: [
          ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 새계정: a.userPrincipalName, ...rawA }),
          ny(2, 2, 1, '이둘', { 지난계정: b.userPrincipalName, 새계정: b.userPrincipalName, 관리자: '-' }),
          ny(1, 1, 1, '새학생', { 매니저: T.toUpperCase() })
        ],
        dir: [a, b],
        people: people(),
        ...over
      })
    );
    return { f, plan, a, b };
  };
  test('계획: 바뀌는 학생만, 새 계정은 만든 뒤, - 는 지우기', () => {
    const { plan } = setup();
    expect(plan.columnIssues).toEqual([]);
    expect((plan.managers || []).map((m) => [m.name, m.before, m.after, !!m.userId])).toEqual([
      ['김하나', T, T2, true],
      ['이둘', T, '', true],
      ['새학생', '', T, false]
    ]);
    expect(planCounts(plan).manager).toBe(3);
    expect(itemsOf(plan).filter((x) => x.kind === 'manager')).toHaveLength(3);
  });
  test('바꾸기·되돌리기(새 계정은 만든 뒤 관리자를 정함)', async () => {
    const { f, plan, a, b } = setup();
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    const ms = r.items.filter((x) => x.kind === 'manager');
    expect(ms.map((x) => x.status)).toEqual(['done', 'done', 'done']);
    expect(f.users[a.id].manager).toMatchObject({ id: 't2' });
    expect(f.users[b.id].manager).toBeNull();
    const nid = Object.keys(f.users).find((k) => f.users[k].displayName.indexOf('새학생') >= 0) as string;
    expect(f.users[nid].manager).toMatchObject({ id: 't1' });
    await rollbackSaRun(depsOf(f), r.at, { deleteCreated: false });
    expect(f.users[a.id].manager).toMatchObject({ id: 't1' });
    expect(f.users[b.id].manager).toMatchObject({ id: 't1' });
    expect(f.users[nid].manager).toBeNull();
  });
  test('그사이 누가 바꾼 관리자는 덮어쓰지 않음, 테스트 주소는 바꾸지 않음', async () => {
    const { f, plan, a } = setup();
    f.users[a.id].manager = { id: 't2', mail: T2 };
    const r = await applySaPlan(depsOf(f), plan, { password: PW, resetPassword: false });
    expect(r.items.find((x) => x.kind === 'manager' && x.userId === a.id)).toMatchObject({ status: 'skipped', note: '이미 그 관리자였음' });
    const g = setup();
    const r2 = await applySaPlan(depsOf(g.f, { test: true }), g.plan, { password: PW, resetPassword: false });
    expect(r2.items.filter((x) => x.kind === 'manager').map((x) => x.status)).toEqual(['simulated', 'simulated', 'simulated']);
    expect(g.f.calls.filter((c) => /manager/.test(c) && !/^GET/.test(c))).toEqual([]);
  });
  test('못 찾는 메일·학생 계정·메일 모양 아님·학교 계정 목록 없음·지금 관리자 모름은 그 칸만 건너뜀', () => {
    expect(setup({}, { 관리자: 'nobody@' + D }).plan.columnIssues.map((x) => x.text).join()).toContain('찾지 못해');
    expect(setup({}, { 관리자: up(26, '10101') }).plan.columnIssues.map((x) => x.text).join()).toMatch(/자기 자신|학생 계정/);
    expect(setup({}, { 관리자: '담임' }).plan.columnIssues.map((x) => x.text).join()).toContain('메일 주소 모양이 아니');
    const none = setup({ people: undefined });
    expect(none.plan.columnIssues.some((x) => /학교 계정 목록을 읽지 못해/.test(x.text))).toBe(true);
    expect((none.plan.managers || []).map((m) => m.after)).toEqual(['']);
    const a = acct(up(26, '10101'), '김하나');
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 새계정: a.userPrincipalName, 관리자: T2 })], dir: [a], people: people() }));
    expect(p.columnIssues.map((x) => x.text).join()).toContain('지금 관리자(매니저)를 읽지 못해');
  });
  test('지금 관리자 그대로(로그인 주소로 적어도)면 검사·바꾸기 없음, 지우기는 계정 목록 없이도', () => {
    const a = acct(up(26, '10101'), '김하나', { manager: { id: 'g1', mail: 'guest@other.kr' } });
    const p = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: a.userPrincipalName, 새계정: a.userPrincipalName, 관리자: 'guest@other.kr' })], dir: [a], people: people() }));
    expect(p.columnIssues).toEqual([]);
    expect(p.managers).toEqual([]);
    const b = acct(up(26, '10101'), '김하나', { manager: { id: 't1', mail: T, userPrincipalName: 't1.upn@' + D } });
    const pp = people();
    pp[0].userPrincipalName = 't1.upn@' + D;
    const p2 = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: b.userPrincipalName, 새계정: b.userPrincipalName, 관리자: 'mailto:T1.UPN@' + D })], dir: [b], people: pp }));
    expect(p2.managers).toEqual([]);
    const p3 = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: b.userPrincipalName, 새계정: b.userPrincipalName, 관리자: '-' })], dir: [b] }));
    expect(p3.columnIssues).toEqual([]);
    expect((p3.managers || []).map((m) => m.after)).toEqual(['']);
    const off = people();
    off[1].accountEnabled = false;
    const p4 = buildPlan(input({ list: [ny(2, 1, 1, '김하나', { 지난계정: b.userPrincipalName, 새계정: b.userPrincipalName, 관리자: T2 })], dir: [b], people: off }));
    expect(p4.columnIssues.map((x) => x.text).join()).toContain('로그인이 막힌');
  });
  test('받은 양식에 지금 관리자, 새 계정에 국가 또는 지역', () => {
    const a = acct(up(26, '10101'), '김하나', { manager: { id: 't1', mail: T } });
    const l = accountList([a], [], {}, [], D);
    expect(UPLOAD_HEADERS[16]).toBe('관리자(매니저)');
    expect(l.upload[0][16]).toBe(T);
    expect(createBody({ toUpn: up(27, '10101'), toDisplay: '김하나', grade: 1, cls: 1, name: '김하나' }, PW, 'KR').country).toBe('대한민국');
  });
});
