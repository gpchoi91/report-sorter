/**
 * 2회차 점검에서 고친 학적변동·졸업생(R2H-1·2·3·5·6·7). 이름·주소는 지어낸 값
 */
import { ICUser } from './m365Center';
import { IEaInput, IEaRow, enrollTodo, latestRows, rowItemKey, rowWho, sameName } from './enrollAccounts';
import { patchDone, sentKeyOf, unsentOf, enrollRecipients } from './enrollNotify';
import { IEnrollEntry } from './enrollment';
import { gradCandidates } from './graduates';
import { IStudent } from './classify';
import { YEAR_STEPS } from './yearChecklist';

const u = (id: string, local: string, name: string, on: boolean = true): ICUser =>
  ({ id, userPrincipalName: `${local}@s.kr`, displayName: name, accountEnabled: on, assignedLicenses: on ? [{ skuId: 'L' }] : [], licenseAssignmentStates: [] }) as unknown as ICUser;
const inp = (users: ICUser[], rows: IEaRow[], o: Partial<IEaInput> = {}): IEaInput =>
  ({ rows, users, groups: [], runs: [], prefix: '26', domain: 's.kr', nameFormat: 'name', now: Date.parse('2026-12-26T03:00:00Z'), ...o }) as IEaInput;
const st = (id: string, name: string, formalName?: string): IStudent => ({ grade: +id.charAt(0), cls: +id.slice(1, 3), num: +id.slice(3), name, ...(formalName ? { formalName } : {}) });

describe('R2H-2 정식 이름으로 적은 학적변동 줄', () => {
  it('할 일 열쇠와 목록 열쇠가 같고, 목록에서 그 학생 계정을 찾는다', () => {
    const roster = [st('10307', '가상이', 'MAPLE TESTNAME')];
    const row: IEaRow = { kind: '전출', id: '10307', name: 'MAPLE TESTNAME', outDate: '2026-12-20', inDate: '', row: 5 } as IEaRow;
    const acct = u('a', '26_10307', '가상이');
    const todo = enrollTodo(inp([acct], [row], { roster }));
    expect(todo.map((x) => x.action)).toEqual(['block']);
    expect(rowItemKey(row, roster)).toBe(todo[0].key);
    expect(latestRows([row], roster)[todo[0].key].row).toBe(5);
    expect(sameName(acct, rowWho(row, roster))).toBe(true);
    // 명단에 없는 학생·지난 학년도 줄은 적힌 이름 그대로
    expect(rowItemKey(row, [])).toBe(rowItemKey(row));
    expect(rowItemKey({ ...row, year: 2025 }, roster)).toBe(rowItemKey(row));
  });
});

describe('R2H-3 2월에 학생 계정을 새 학년도로 바꾼 뒤', () => {
  const now = Date.parse('2027-02-25T03:00:00Z');
  const row = (id: string, name: string): IEaRow => ({ kind: '전입', id, name, outDate: '', inDate: '2026-09-01', row: 3 }) as IEaRow;
  it('올해 전입생이 27_새학번으로 바뀌었으면 만들기를 다시 띄우지 않는다', () => {
    const users = [u('g', '26_30101', '졸가람'), u('b', '27_30215', '정네온'), u('d', '27_20311', '박다섬')];
    const rows = [row('20128', '정네온'), row('10405', '박다섬')];
    expect(enrollTodo(inp(users, rows, { now }))).toEqual([]);
    // 명단을 바꾸기 전·뒤 모두
    expect(enrollTodo(inp(users, rows, { now, roster: [st('20128', '정네온'), st('10405', '박다섬')] }))).toEqual([]);
    expect(enrollTodo(inp(users, rows, { now, roster: [st('30215', '정네온'), st('20311', '박다섬')] }))).toEqual([]);
  });
  it('다른 학생일 수 있으면 만들기를 그대로 띄운다', () => {
    const one = [row('20128', '정네온')];
    const acts = (users: ICUser[], roster?: IStudent[]): string[] => enrollTodo(inp(users, one, { now, roster })).map((x) => x.action);
    // 명단에 같은 이름의 다른 학생, 같은 이름 계정 둘, 학년이 맞지 않음, 막힌 계정, 올해 앞자리 계정
    expect(acts([u('b', '27_30215', '정네온')], [st('20511', '정네온')])).toEqual(['create']);
    expect(acts([u('b', '27_30215', '정네온'), u('c', '27_20101', '정네온')])).toEqual(['create']);
    expect(acts([u('b', '27_10215', '정네온')])).toEqual(['create']);
    expect(acts([u('b', '27_30215', '정네온', false)])).toEqual(['create']);
    expect(acts([u('b', '26_30215', '정네온')])).toEqual(['create']);
    expect(acts([])).toEqual(['create']);
  });
  it('졸업생 후보: 달력은 2026이어도 27_ 계정이 더 많으면 26_ 3학년을 찾는다', () => {
    const f = { v: 1 as const, batches: [] };
    const done = [u('g1', '26_30101', '졸가람'), u('g2', '26_30102', '졸나루'), u('a', '27_30101', '이음'), u('b', '27_20101', '고을'), u('c', '27_30102', '다솔')];
    const r = gradCandidates(done, 2026, ['이음'], f);
    expect(r.prefix).toBe('27');
    expect(r.list.map((x) => [x.user.id, x.likely])).toEqual([['g1', true], ['g2', true]]);
    // 아직 바꾸는 중(27_가 적음)·바꾸기 전은 그대로 없음
    expect(gradCandidates([...done.slice(0, 3), u('x', '26_20101', '라온')], 2026, [], f)).toEqual({ prefix: '26', list: [] });
    // 지금 명단에 있는 계정은 고를 수 없게 그대로 표시
    expect(gradCandidates(done, 2026, [], f, ['26_30101@s.kr']).list[0].inRoster).toBe(true);
  });
});

it('R2H-6 휴학 막기 안내에 돌아온 학생이면 막지 말라고 적는다', () => {
  const row = { kind: '휴학', id: '10101', name: '가온비', outDate: '2026-04-01', inDate: '', row: 2 } as IEaRow;
  const t = enrollTodo(inp([u('a', '26_10101', '가온비')], [row]));
  expect(t.map((x) => x.action)).toEqual(['hold']);
  expect(t[0].note).toContain("막지 말고 '이미 처리함'을 체크해 주세요");
});

it('R2H-7 인수인계 문서의 졸업생 찾기: 방금 끝난 학년도와 3학년, 후보 찾기를 먼저', () => {
  const s = YEAR_STEPS.filter((x) => x.id === 'graduates')[0];
  expect(s.what).toContain('26_3*');
  expect(s.what).toContain('졸업생 후보 찾기');
  expect(s.what).not.toContain('24_*');
});

describe('R2H-1·5 이번에 기록한 학생과 1:1 알림', () => {
  const e = (id: string, name: string, kind: string = '전출'): IEnrollEntry => ({ kind, id, name, birth: '', from: '', to: '', outDate: '2026-12-20', inDate: '', reason: '', neis: '', teacher: '' });
  const hrs = [{ grade: 1, cls: 3, teacherName: '담삼', teacherEmail: 't3@x' }, { grade: 1, cls: 4, teacherName: '담사', teacherEmail: 't4@x' }];
  it('고친 줄은 새 내용으로, 지운 줄은 빠진다', () => {
    const list = [{ ...e('10307', '가람이'), row: 5 }, { ...e('10401', '나루이'), row: 6 }];
    const fixed = patchDone(list, 5, e('10407', '가람이'));
    expect(fixed.map((x) => [x.row, x.id])).toEqual([[5, '10407'], [6, '10401']]);
    expect(enrollRecipients(fixed.slice(0, 1), hrs).map((r) => r.name)).toEqual(['담사']);
    expect(patchDone(list, 5).map((x) => x.row)).toEqual([6]);
    expect(patchDone(list, 9, e('1', 'x'))).toBe(list);
  });
  it('학생을 더 기록해도 이미 보낸 학생 줄은 빼고, 고친 줄은 다시 보낸다', () => {
    const a = { ...e('10307', '가람이'), row: 5 };
    const b = { ...e('10308', '나루이'), row: 6 };
    const sent = { [sentKeyOf(a, 'T3@x')]: true };
    const left = (l: IEnrollEntry[]): string[] => {
      const r = unsentOf(enrollRecipients(l, hrs)[0], sent, 't3@x');
      return r ? r.items.map((x) => x.entry.name) : [];
    };
    expect(left([a])).toEqual([]);
    expect(left([a, b])).toEqual(['나루이']);
    expect(left([{ ...a, outDate: '2026-12-21' }, b])).toEqual(['가람이', '나루이']);
  });
});
