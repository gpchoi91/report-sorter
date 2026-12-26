// exceljs가 쓰는 uuid(ESM)를 jest에서 대신한다
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { loadExcelJS, loadWorkbook, sheetToRows } from './excelSplit';
import { HELP_SHEET } from './newYearTemplate';
import { TestGuard } from './testGuard';
import {
  ACCT_HEADERS,
  ACCT_SHEET,
  AcctValues,
  IAcctChange,
  IAcctDeps,
  IAcctHistory,
  IAcctRun,
  IAcctUser,
  RUN_LOCK_MS,
  USER_WRITE_SCOPE,
  acctTemplateRows,
  applyAcctPlan,
  buildAcctPlan,
  buildAcctTemplate,
  canRollback,
  consentError,
  ensureWriteScope,
  fieldCount,
  hasAcctErrors,
  headerField,
  loadAcctUsers,
  othersRunning,
  parseAcctSheets,
  patchBody,
  patchError,
  phoneWarning,
  rollbackAcctRun,
  mergeRun,
  samePlan,
  staffAccounts,
  trimRuns,
  valuesOf
} from './accountSync';

// ---------------------------------------------------------------- 도우미

// 예전(1.93) 머리글 순서로 적은 양식도 그대로 읽는지 함께 본다
const H = ['이름', '메일', '부서', '직책', '내선', '사무실', '성', '이름(성 빼고)', '표시 이름'];
const sheet = (rows: string[][], name = ACCT_SHEET): { name: string; rows: string[][] }[] => [{ name, rows }];
const parse = (rows: string[][]): ReturnType<typeof parseAcctSheets> => parseAcctSheets(sheet(rows));
const errs = (p: { issues: { level: string; text: string }[] }): string[] => p.issues.filter((x) => x.level === 'error').map((x) => x.text);
const warns = (p: { issues: { level: string; text: string }[] }): string[] => p.issues.filter((x) => x.level === 'warn').map((x) => x.text);

function user(id: string, o: Partial<IAcctUser> = {}): IAcctUser {
  return {
    id,
    displayName: o.displayName || `선생${id}`,
    mail: o.mail === undefined ? `${id}@school.kr` : o.mail,
    userPrincipalName: o.userPrincipalName || `${id}@school.kr`,
    department: o.department === undefined ? '교무부' : o.department,
    jobTitle: o.jobTitle === undefined ? '교사' : o.jobTitle,
    businessPhones: o.businessPhones === undefined ? ['100'] : o.businessPhones,
    officeLocation: o.officeLocation === undefined ? '본관 교무실' : o.officeLocation,
    accountEnabled: o.accountEnabled === undefined ? true : o.accountEnabled,
    onPremisesSyncEnabled: o.onPremisesSyncEnabled === undefined ? null : o.onPremisesSyncEnabled,
    ...('manager' in o ? { manager: o.manager } : {})
  };
}

/** 가짜 Microsoft 365: 사용자 값을 기억하고 PATCH를 반영한다 */
class FakeTenant {
  public users: { [id: string]: IAcctUser } = {};
  public patches: { id: string; body: Record<string, unknown>; scopes?: string[] }[] = [];
  public fail: { [id: string]: { status: number; message?: string } } = {};
  /** 이 사용자는 PATCH 뒤 n번 읽을 때까지 예전 값이 보인다(늦은 반영) */
  public lag: { [id: string]: number } = {};
  private stale: { [id: string]: IAcctUser } = {};
  public history: IAcctHistory | undefined;
  public saveFails = 0;
  public saveFailAfter = -1;
  public saves = 0;
  public meId = 'me';
  constructor(list: IAcctUser[]) {
    list.forEach((u) => (this.users[u.id] = { ...u }));
  }
  public deps(o: Partial<IAcctDeps> = {}): IAcctDeps {
    return {
      call: this.call,
      loadHistory: async () => (this.history ? JSON.parse(JSON.stringify(this.history)) : undefined),
      saveHistory: async (h) => {
        this.saves++;
        if (this.saveFails > 0) {
          this.saveFails--;
          throw Object.assign(new Error('save'), { status: 503 });
        }
        if (this.saveFailAfter >= 0 && this.saves > this.saveFailAfter) throw Object.assign(new Error('save'), { status: 503 });
        this.history = JSON.parse(JSON.stringify(h));
      },
      me: { id: this.meId, name: '관리자', mail: 'admin@school.kr' },
      test: false,
      sleep: async () => undefined,
      now: () => new Date('2026-12-10T10:00:00Z'),
      ...o
    };
  }
  public managerCalls: { method: string; id: string; to?: string }[] = [];
  public call = async <T,>(method: string, path: string, body?: unknown, _h?: Record<string, string>, scopes?: string[]): Promise<T> => {
    const mg = /^\/users\/([^/?]+)\/manager\/\$ref$/.exec(path);
    if (mg) {
      const id = decodeURIComponent(mg[1]);
      const ref = String(((body || {}) as { '@odata.id'?: string })['@odata.id'] || '');
      const to = ref ? decodeURIComponent(ref.split('/').pop() || '') : undefined;
      this.managerCalls.push({ method, id, to });
      if (this.fail[id]) throw Object.assign(new Error('x'), { status: this.fail[id].status });
      const cur = this.users[id];
      if (method === 'DELETE') {
        if (!cur.manager) throw Object.assign(new Error('nf'), { status: 404 });
        this.users[id] = { ...cur, manager: null };
      } else {
        const t = this.users[to as string];
        this.users[id] = { ...cur, manager: { id: t.id, mail: t.mail, userPrincipalName: t.userPrincipalName, displayName: t.displayName } };
      }
      return undefined as unknown as T;
    }
    const m = /^\/users\/([^?]+)/.exec(path);
    if (method === 'GET' && path.indexOf('/users?') === 0) return { value: Object.keys(this.users).map((k) => this.users[k]) } as unknown as T;
    if (method === 'GET' && path.indexOf('/me') === 0) return { id: this.meId } as unknown as T;
    if (m) {
      const id = decodeURIComponent(m[1]);
      const u = this.users[id];
      if (method === 'GET') {
        if (!u) throw Object.assign(new Error('nf'), { status: 404 });
        if (this.lag[id] && this.stale[id]) {
          this.lag[id]--;
          return { ...this.stale[id] } as unknown as T;
        }
        return { ...u } as unknown as T;
      }
      if (method === 'PATCH') {
        this.patches.push({ id, body: body as Record<string, unknown>, scopes });
        if (this.fail[id]) throw Object.assign(new Error(this.fail[id].message || 'x'), { status: this.fail[id].status });
        if (!u) throw Object.assign(new Error('nf'), { status: 404 });
        this.stale[id] = { ...u };
        this.users[id] = { ...u, ...(body as object) } as IAcctUser;
        return undefined as unknown as T;
      }
    }
    throw new Error(`unexpected ${method} ${path}`);
  };
}

function planFor(rows: string[][], users: IAcctUser[]): ReturnType<typeof buildAcctPlan> {
  return buildAcctPlan(parse(rows), users);
}

// ---------------------------------------------------------------- 엑셀 읽기

describe('계정 정보 엑셀 읽기', () => {
  it('1. 머리글 여러 이름을 알아본다', () => {
    expect(headerField('이메일')).toBe('mail');
    expect(headerField('학교 메일')).toBe('mail');
    expect(headerField('E-mail')).toBe('mail');
    expect(headerField('소속')).toBe('department');
    expect(headerField('직위')).toBe('jobTitle');
    expect(headerField('전화번호')).toBe('businessPhones');
    expect(headerField('근무 장소')).toBe('officeLocation');
    expect(headerField('성명')).toBe('name');
    expect(headerField('비고')).toBeUndefined();
  });

  it("2. '사무실 전화'는 사무실이 아니라 내선", () => {
    expect(headerField('사무실 전화')).toBe('businessPhones');
    expect(headerField('사무실')).toBe('officeLocation');
  });

  it('3. 제목 줄이 위에 있어도 머리글을 찾는다', () => {
    const p = parse([['2027학년도 교직원 정보'], [], H, ['김가', 'a@school.kr', '연구부', '', '', '']]);
    expect(p.rows).toHaveLength(1);
    expect(p.rows[0].row).toBe(4);
  });

  it('4. 메일 칸이 없으면 오류', () => {
    const p = parse([['이름', '부서'], ['김가', '연구부']]);
    expect(errs(p)[0]).toContain('머리글');
    expect(p.rows).toHaveLength(0);
  });

  it('5. 메일 칸만 있고 바꿀 칸이 없으면 오류', () => {
    const p = parse([['이름', '메일'], ['김가', 'a@school.kr']]);
    expect(hasAcctErrors(p)).toBe(true);
  });

  it('6. 같은 칸이 두 번이면 오류', () => {
    const p = parse([['메일', '부서', '소속'], ['a@school.kr', '연구부', '교무부']]);
    expect(errs(p).some((t) => t.indexOf("'부서' 칸이 2개") >= 0)).toBe(true);
  });

  it('7. 빈 줄은 건너뛴다', () => {
    const p = parse([H, [], ['', '', '', '', '', ''], ['김가', 'a@school.kr', '연구부']]);
    expect(p.rows).toHaveLength(1);
    expect(p.issues).toHaveLength(0);
  });

  it('8. 빈 칸은 그대로 둠(바꿀 값에 넣지 않음)', () => {
    const p = parse([H, ['김가', 'a@school.kr', '연구부', '', '', '']]);
    expect(p.rows[0].set).toEqual({ department: '연구부' });
  });

  it("9. '-'는 지우기", () => {
    const p = parse([H, ['김가', 'a@school.kr', '-', '', '-', '']]);
    expect(p.rows[0].set).toEqual({ department: '', businessPhones: '' });
  });

  it("10. '지움'·'(지움)'도 지우기", () => {
    const p = parse([H, ['김가', 'a@school.kr', '지움', '(지움)', '', '']]);
    expect(p.rows[0].set).toEqual({ department: '', jobTitle: '' });
  });

  it('11. 메일 없이 값만 있으면 오류', () => {
    const p = parse([H, ['김가', '', '연구부']]);
    expect(errs(p)[0]).toContain('메일이 비어');
    expect(p.rows).toHaveLength(0);
  });

  it('12. 이름만 있는 줄도 메일이 없으면 알려 준다', () => {
    const p = parse([H, ['김가']]);
    expect(errs(p)).toHaveLength(1);
  });

  it('13. 메일 모양이 아니면 오류', () => {
    const p = parse([H, ['김가', 'kimga', '연구부'], ['이나', 'a@b', '연구부']]);
    expect(errs(p)).toHaveLength(2);
  });

  it('14. mailto:·<메일>·대문자도 정리해 읽는다', () => {
    const p = parse([H, ['김가', 'mailto:A@School.KR', '연구부'], ['이나', '이나 <B@school.kr>', '교무부']]);
    expect(p.rows.map((r) => r.mail)).toEqual(['a@school.kr', 'b@school.kr']);
  });

  it('15. 같은 메일이 두 줄이면 둘 다 빼고 오류', () => {
    const p = parse([H, ['김가', 'a@school.kr', '연구부'], ['김가', 'A@school.kr', '교무부'], ['이나', 'b@school.kr', '교무부']]);
    expect(errs(p)).toHaveLength(1);
    expect(p.rows.map((r) => r.mail)).toEqual(['b@school.kr']);
  });

  it('16. 너무 긴 값은 오류, 그 줄은 뺀다', () => {
    const p = parse([H, ['김가', 'a@school.kr', '가'.repeat(65)]]);
    expect(errs(p)[0]).toContain('너무 깁니다');
    expect(p.rows).toHaveLength(0);
  });

  it('17. 메일만 있고 바꿀 칸이 모두 비면 조용히 건너뜀', () => {
    const p = parse([H, ['김가', 'a@school.kr', '', '', '', '']]);
    expect(p.rows[0].set).toEqual({});
    expect(p.issues).toHaveLength(0);
    expect(buildAcctPlan(p, [user('a')]).changes).toHaveLength(0);
  });

  it('18. 줄바꿈·특수 공백을 한 칸으로', () => {
    const p = parse([H, ['김가', ' a@school.kr ', '연구\n부', ' 부장 ', '', '']]);
    expect(p.rows[0].set).toEqual({ department: '연구 부', jobTitle: '부장' });
  });

  it("19. '작성 방법' 시트 같은 다른 시트는 건너뛰고 머리글 있는 시트를 고른다", () => {
    const p = parseAcctSheets([
      { name: HELP_SHEET, rows: [['메일은 꼭 적습니다']] },
      { name: ACCT_SHEET, rows: [H, ['김가', 'a@school.kr', '연구부']] }
    ]);
    expect(p.sheet).toBe(ACCT_SHEET);
    expect(p.rows).toHaveLength(1);
  });

  it('20. 줄이 너무 많으면 오류', () => {
    const rows = [H].concat(Array.from({ length: 2001 }, (_, i) => [`t${i}`, `t${i}@school.kr`, '연구부']));
    expect(errs(parse(rows))[0]).toContain('줄이 너무 많습니다');
  });

  it('21. 내선 앞 0은 그대로(글자로 읽음)', () => {
    const p = parse([H, ['김가', 'a@school.kr', '', '', '0123', '']]);
    expect(p.rows[0].set.businessPhones).toBe('0123');
  });

  it('22. 바꿀 칸 일부만 있는 엑셀(메일·내선만)', () => {
    const p = parse([['메일', '내선'], ['a@school.kr', '201']]);
    expect(p.fields).toEqual(['businessPhones']);
    expect(p.rows[0].set).toEqual({ businessPhones: '201' });
  });
});

// ---------------------------------------------------------------- 비교

describe('지금 값과 비교(미리 보기)', () => {
  const base = [user('a'), user('b', { mail: 'b.kim@school.kr', userPrincipalName: 'b@school.kr' })];

  it('23. 메일로 계정을 찾고 바뀌는 항목만', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '연구부', '교사', '100', '']], base);
    expect(p.changes).toHaveLength(1);
    expect(p.changes[0].after).toEqual({ department: '연구부' });
    expect(p.changes[0].before.department).toBe('교무부');
  });

  it('24. 로그인 주소(UPN)로도 찾는다', () => {
    const p = planFor([H, ['선생b', 'b@school.kr', '연구부']], base);
    expect(p.changes[0].userId).toBe('b');
  });

  it('25. 없는 계정은 오류', () => {
    const p = planFor([H, ['누구', 'zz@school.kr', '연구부']], base);
    expect(errs(p)[0]).toContain('찾지 못했습니다');
    expect(p.changes).toHaveLength(0);
  });

  it('26. 학생 계정은 바꾸지 않는다', () => {
    const p = planFor([H, ['학생', '10101@school.kr', '연구부']], [user('s', { mail: '10101@school.kr', userPrincipalName: '10101@school.kr' })]);
    expect(errs(p)[0]).toContain('학생 계정');
  });

  it('27. 학교 서버 동기화 계정은 오류', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '연구부']], [user('a', { onPremisesSyncEnabled: true })]);
    expect(errs(p)[0]).toContain('Active Directory');
  });

  it('28. 값이 모두 같으면 바꿀 것 없음으로 센다', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '교무부', '교사', '100', '본관 교무실']], base);
    expect(p.changes).toHaveLength(0);
    expect(p.same).toBe(1);
  });

  it('29. 이름이 다르면 경고(바꾸기에는 포함)', () => {
    const p = planFor([H, ['홍길동', 'a@school.kr', '연구부']], base);
    expect(p.changes).toHaveLength(1);
    expect(warns(p)[0]).toContain('이름');
  });

  it('30. 괄호 교과·띄어쓰기 차이는 같은 이름으로 본다', () => {
    const p = planFor([H, ['김 영수(국어)', 'a@school.kr', '연구부']], [user('a', { displayName: '김영수' })]);
    expect(warns(p)).toHaveLength(0);
  });

  it('31. 사용 중지 계정은 경고', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '연구부']], [user('a', { accountEnabled: false })]);
    expect(warns(p)[0]).toContain('사용 중지');
  });

  it('32. 내선에 글자가 섞이면 경고', () => {
    expect(phoneWarning('백이십')).toBeDefined();
    expect(phoneWarning('032-123-4567')).toBeUndefined();
    expect(phoneWarning('내선 123')).toBeUndefined();
    const p = planFor([H, ['선생a', 'a@school.kr', '', '', 'abc']], base);
    expect(warns(p).length).toBeGreaterThan(0);
  });

  it('33. 메일·로그인 주소를 따로 적어 같은 계정이 두 줄이면 뒤 줄은 오류', () => {
    const p = planFor([H, ['선생b', 'b.kim@school.kr', '연구부'], ['선생b', 'b@school.kr', '교무부']], base);
    expect(p.changes).toHaveLength(1);
    expect(errs(p)[0]).toContain('같은 계정');
  });

  it('34. 같은 메일을 쓰는 계정이 둘이면 오류', () => {
    const p = planFor([H, ['x', 'x@school.kr', '연구부']], [user('x1', { mail: 'x@school.kr' }), user('x2', { mail: 'x@school.kr', userPrincipalName: 'x2@school.kr' })]);
    expect(errs(p)[0]).toContain('2개');
  });

  it('35. 지금 비어 있는 값을 지우라고 하면 바꿀 것 없음', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '', '', '', '-']], [user('a', { officeLocation: null })]);
    expect(p.same).toBe(1);
  });

  it('36. 내선이 여러 개면 첫 번째로 비교', () => {
    expect(valuesOf(user('a', { businessPhones: ['200', '300'] })).businessPhones).toBe('200');
    const p = planFor([H, ['선생a', 'a@school.kr', '', '', '200']], [user('a', { businessPhones: ['200', '300'] })]);
    expect(p.same).toBe(1);
  });

  it('37. Microsoft 365의 null 값은 빈 값으로', () => {
    expect(valuesOf(user('a', { department: null, jobTitle: null, businessPhones: null, officeLocation: null }))).toEqual({
      department: '',
      jobTitle: '',
      businessPhones: '',
      officeLocation: '',
      surname: '',
      givenName: '',
      displayName: '선생a',
      manager: ''
    });
  });

  it('38. 계획 항목 수 세기', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '연구부', '부장', '', ''], ['선생b', 'b@school.kr', '연구부']], base);
    expect(fieldCount(p.changes)).toBe(3);
  });
});

describe('PATCH 본문·계획 비교', () => {
  it('39. 지우기는 null, 내선은 목록', () => {
    expect(patchBody({ department: '', businessPhones: '' })).toEqual({ department: null, businessPhones: [] });
    expect(patchBody({ jobTitle: '부장', businessPhones: '201' })).toEqual({ jobTitle: '부장', businessPhones: ['201'] });
  });

  const ch = (before: string, after: string): IAcctChange => ({
    row: 2,
    name: 'a',
    mail: 'a@school.kr',
    userId: 'a',
    displayName: 'a',
    before: { department: before, jobTitle: '', businessPhones: '', officeLocation: '', surname: '', givenName: '', displayName: 'a', manager: '' },
    after: { department: after },
    warnings: []
  });

  it('40. 같은 계획이면 true', () => {
    expect(samePlan([ch('교무부', '연구부')], [ch('교무부', '연구부')])).toBe(true);
  });

  it('41. 그사이 지금 값이 바뀌었으면 false', () => {
    expect(samePlan([ch('교무부', '연구부')], [ch('학생부', '연구부')])).toBe(false);
    expect(samePlan([ch('교무부', '연구부')], [])).toBe(false);
  });
});

// ---------------------------------------------------------------- 실행

function changesFor(t: FakeTenant, rows: string[][]): IAcctChange[] {
  return buildAcctPlan(parse([H].concat(rows)), Object.keys(t.users).map((k) => t.users[k])).changes;
}

describe('바꾸기 실행', () => {
  it('42. 기록(바꾸기 전 값)을 먼저 남긴 뒤 바꾸고, 끝을 기록한다', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    const order: string[] = [];
    const d = t.deps();
    const save = d.saveHistory;
    d.saveHistory = async (h) => {
      order.push(`save:${h.runs[0].status}`);
      await save(h);
    };
    const call = d.call;
    d.call = async (m, p, b, h, s) => {
      if (m === 'PATCH') order.push('patch');
      return call(m, p, b, h, s);
    };
    const r = await applyAcctPlan(d, changesFor(t, [['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '', '부장']]));
    expect(order[0]).toBe('save:running');
    expect(order.filter((x) => x === 'patch')).toHaveLength(2);
    expect(order[order.length - 1]).toBe('save:done');
    expect(r.ok).toBe(2);
    expect(t.users.a.department).toBe('연구부');
    expect(t.users.b.jobTitle).toBe('부장');
    expect(t.history!.runs[0].items[0].before.department).toBe('교무부');
  });

  it('43. 쓰기 권한(User.ReadWrite.All)으로 PATCH', async () => {
    const t = new FakeTenant([user('a')]);
    await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    expect(Array.from(t.patches[0].scopes || [])).toEqual([USER_WRITE_SCOPE]);
    expect((t.patches[0].scopes as unknown as { silent?: boolean }).silent).toBe(true);
    expect(t.patches[0].body).toEqual({ department: '연구부' });
  });

  it('44. 기록을 못 남기면 아무것도 바꾸지 않는다', async () => {
    const t = new FakeTenant([user('a')]);
    t.saveFails = 1;
    await expect(applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]))).rejects.toThrow('아무것도 바꾸지 않았습니다');
    expect(t.patches).toHaveLength(0);
  });

  it('45. 한 분이 실패해도 나머지는 바꾸고 까닭을 남긴다', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    t.fail.a = { status: 400, message: 'Invalid value' };
    const r = await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']]));
    expect(r.ok).toBe(1);
    expect(r.failed).toBe(1);
    const a = t.history!.runs[0].items.find((i) => i.userId === 'a')!;
    expect(a.result).toBe('fail');
    expect(a.error).toContain('값을 받지 않았습니다');
    expect(t.history!.runs[0].status).toBe('done');
  });

  it('46. 처음부터 권한 오류가 세 번 이어지면 나머지는 멈춘다', async () => {
    const list = ['a', 'b', 'c', 'd', 'e', 'f', 'g'].map((x) => user(x));
    const t = new FakeTenant(list);
    list.forEach((u) => (t.fail[u.id] = { status: 403 }));
    const r = await applyAcctPlan(t.deps(), changesFor(t, list.map((u) => [u.displayName, `${u.id}@school.kr`, '연구부'])));
    expect(r.stoppedForRights).toBe(true);
    expect(t.patches.length).toBeLessThan(7);
    expect(r.failed).toBe(7);
    expect(t.history!.runs[0].status).toBe('failed');
  });

  it('47. 권한 오류 문구는 관리자 역할을 안내', () => {
    expect(patchError({ status: 403 })).toContain('사용자 관리자');
    expect(patchError({ status: 404 })).toContain('찾지 못했습니다');
    expect(patchError({ status: 400, message: 'onPremisesSyncEnabled' })).toContain('Active Directory');
  });

  it('48. 테스트 주소: 내 계정만 실제로, 다른 분은 기록만', async () => {
    const t = new FakeTenant([user('me'), user('a')]);
    const r = await applyAcctPlan(t.deps({ test: true }), changesFor(t, [['선생me', 'me@school.kr', '연구부'], ['선생a', 'a@school.kr', '연구부']]));
    expect(r.ok).toBe(1);
    expect(r.simulated).toBe(1);
    expect(t.patches.map((p) => p.id)).toEqual(['me']);
    expect(t.users.a.department).toBe('교무부');
    expect(t.history!.runs[0].test).toBe(true);
  });

  it('49. 늦게 반영되면 다시 읽어 확인한다', async () => {
    const t = new FakeTenant([user('a')]);
    t.lag.a = 1;
    const r = await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    expect(r.ok).toBe(1);
    expect(r.unverified).toBe(0);
  });

  it('50. 계속 예전 값이면 확인 중으로 표시', async () => {
    const t = new FakeTenant([user('a')]);
    t.lag.a = 10;
    const r = await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    expect(r.unverified).toBe(1);
    expect(t.history!.runs[0].items[0].result).toBe('unverified');
  });

  it('51. 다른 관리자가 30분 안에 시작한 바꾸기가 있으면 막는다', async () => {
    const t = new FakeTenant([user('a')]);
    t.history = { runs: [{ at: '2026-12-10T09:50:00Z', by: '다른', byMail: 'other@school.kr', status: 'running', items: [] }] };
    await expect(applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]))).rejects.toThrow('진행 중');
    expect(t.patches).toHaveLength(0);
  });

  it('52. 30분이 지난 남의 기록·내 기록은 막지 않는다', async () => {
    const run = (at: string, mail: string): IAcctRun => ({ at, by: 'x', byMail: mail, status: 'running', items: [] });
    const now = Date.parse('2026-12-10T10:00:00Z');
    expect(othersRunning([run('2026-12-10T09:20:00Z', 'other@school.kr')], 'admin@school.kr', now)).toBeUndefined();
    expect(othersRunning([run('2026-12-10T09:59:00Z', 'ADMIN@school.kr')], 'admin@school.kr', now)).toBeUndefined();
    expect(othersRunning([run(new Date(now - RUN_LOCK_MS + 60000).toISOString(), 'other@school.kr')], 'admin@school.kr', now)).toBeDefined();
  });

  it('53. 끝 기록을 못 남겨도 오류로 멈추지 않는다(바꾸기 전 값은 이미 기록됨)', async () => {
    const t = new FakeTenant([user('a')]);
    t.saveFailAfter = 1;
    const r = await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    expect(r.ok).toBe(1);
    expect(t.history!.runs[0].status).toBe('running');
    expect(t.history!.runs[0].items[0].before.department).toBe('교무부');
  });

  it('54. 바꿀 것이 없으면 실행하지 않는다', async () => {
    const t = new FakeTenant([user('a')]);
    await expect(applyAcctPlan(t.deps(), [])).rejects.toThrow('바꿀 것이 없습니다');
  });

  it('55. 기록은 20개까지만 남긴다', async () => {
    const t = new FakeTenant([user('a')]);
    t.history = { runs: Array.from({ length: 20 }, (_, i) => ({ at: `2026-11-${10 + i}T00:00:00Z`, by: 'x', byMail: 'x@school.kr', status: 'done' as const, items: [] })) };
    await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    expect(t.history!.runs).toHaveLength(20);
    expect(t.history!.runs[0].at).toBe('2026-12-10T10:00:00.000Z');
  });

  it('56. 진행 상황을 알린다', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    const seen: string[] = [];
    await applyAcctPlan(t.deps({ onProgress: (d, n) => seen.push(`${d}/${n}`) }), changesFor(t, [['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']]));
    expect(seen[0]).toBe('0/2');
    expect(seen[seen.length - 1]).toBe('2/2');
  });

  it('57. 지우기도 실제로 비운다', async () => {
    const t = new FakeTenant([user('a')]);
    await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '-', '', '-', '-']]));
    expect(valuesOf(t.users.a)).toEqual({ department: '', jobTitle: '교사', businessPhones: '', officeLocation: '', surname: '', givenName: '', displayName: '선생a', manager: '' });
  });
});

// ---------------------------------------------------------------- 되돌리기

async function appliedTenant(rows: string[][], users: IAcctUser[] = [user('a'), user('b')]): Promise<FakeTenant> {
  const t = new FakeTenant(users);
  await applyAcctPlan(t.deps(), changesFor(t, rows));
  return t;
}

describe('되돌리기', () => {
  it('58. 바꾼 값 그대로인 항목을 바꾸기 전 값으로', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부', '부장']]);
    const r = await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(r.ok).toBe(1);
    expect(t.users.a.department).toBe('교무부');
    expect(t.users.a.jobTitle).toBe('교사');
    expect(t.history!.runs[0].rolledBackAt).toBeDefined();
    expect(t.history!.runs[0].rollingBack).toBeUndefined();
  });

  it('59. 그사이 누가 다시 고친 항목은 덮어쓰지 않는다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    t.users.a.department = '학생부';
    const r = await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(r.skipped).toBe(1);
    expect(t.users.a.department).toBe('학생부');
  });

  it('60. 일부 항목만 그사이 바뀌었으면 나머지만 되돌리고 알려 준다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부', '부장']]);
    t.users.a.jobTitle = '교감';
    const r = await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(r.ok).toBe(1);
    expect(t.users.a.department).toBe('교무부');
    expect(t.users.a.jobTitle).toBe('교감');
    expect(t.history!.runs[0].items[0].undoNote).toContain('직함');
  });

  it('61. 바꾸지 못했던 분은 되돌릴 것 없음', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    t.fail.a = { status: 400 };
    await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']]));
    delete t.fail.a;
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    const items = t.history!.runs[0].items;
    expect(items.find((i) => i.userId === 'a')!.undo).toBe('none');
    expect(items.find((i) => i.userId === 'b')!.undo).toBe('ok');
    expect(t.patches.filter((p) => p.id === 'a')).toHaveLength(1);
  });

  it('62. 테스트 기록은 다른 분을 건드리지 않고 되돌린 것으로 표시', async () => {
    const t = new FakeTenant([user('me'), user('a')]);
    await applyAcctPlan(t.deps({ test: true }), changesFor(t, [['선생me', 'me@school.kr', '연구부'], ['선생a', 'a@school.kr', '연구부']]));
    const r = await rollbackAcctRun(t.deps({ test: true }), t.history!.runs[0].at);
    expect(r.simulated).toBe(1);
    expect(r.ok).toBe(1);
    expect(t.users.me.department).toBe('교무부');
    expect(t.patches.every((p) => p.id === 'me')).toBe(true);
  });

  it('63. 되돌리기에 실패한 분이 있으면 되돌림 표시를 하지 않아 다시 할 수 있다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']]);
    t.fail.a = { status: 503 };
    const r1 = await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(r1.failed).toBe(1);
    expect(t.history!.runs[0].rolledBackAt).toBeUndefined();
    expect(canRollback(t.history!.runs[0])).toBe(true);
    delete t.fail.a;
    const r2 = await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(r2.ok).toBe(1); // a만 다시
    expect(t.users.a.department).toBe('교무부');
    expect(t.history!.runs[0].rolledBackAt).toBeDefined();
  });

  it('64. 이미 되돌린 기록은 다시 되돌리지 않는다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    await expect(rollbackAcctRun(t.deps(), t.history!.runs[0].at)).rejects.toThrow('이미');
  });

  it('65. 없는 기록이면 알려 준다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    await expect(rollbackAcctRun(t.deps(), 'nope')).rejects.toThrow('찾지 못했습니다');
  });

  it('66. 끝나지 않은(창을 닫은) 기록도 지금 값을 보고 되돌린다', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    t.users.a.department = '연구부'; // a는 바뀌었고 b는 못 바뀐 채 멈춤
    t.history = {
      runs: [
        {
          at: '2026-12-10T08:00:00Z',
          by: '관리자',
          byMail: 'admin@school.kr',
          status: 'running',
          items: [
            { userId: 'a', mail: 'a@school.kr', name: 'a', before: valuesOf(user('a')), after: { department: '연구부' } },
            { userId: 'b', mail: 'b@school.kr', name: 'b', before: valuesOf(user('b')), after: { department: '연구부' } }
          ]
        }
      ]
    };
    const r = await rollbackAcctRun(t.deps(), '2026-12-10T08:00:00Z');
    expect(r.ok).toBe(1);
    expect(t.users.a.department).toBe('교무부');
    expect(t.history!.runs[0].items[1].undo).toBe('none');
  });

  it('67. 되돌리기 시작을 기록하지 못하면 아무것도 바꾸지 않는다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    const n = t.patches.length;
    t.saveFails = 1;
    await expect(rollbackAcctRun(t.deps(), t.history!.runs[0].at)).rejects.toThrow('아무것도 바꾸지 않았습니다');
    expect(t.patches).toHaveLength(n);
  });

  it('68. 되돌리기도 다른 관리자 진행 중이면 막는다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    t.history!.runs.unshift({ at: '2026-12-10T09:55:00Z', by: '다른', byMail: 'other@school.kr', status: 'running', items: [] });
    await expect(rollbackAcctRun(t.deps(), t.history!.runs[1].at)).rejects.toThrow('진행 중');
  });

  it('69. 지운 값을 되돌리면 다시 채운다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '', '', '-', '-']]);
    expect(valuesOf(t.users.a).businessPhones).toBe('');
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(valuesOf(t.users.a)).toEqual(valuesOf(user('a')));
  });

  it('70. 되돌리면 기록 순서는 그대로', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    const d2 = t.deps({ now: () => new Date('2026-12-10T11:00:00Z') });
    await applyAcctPlan(d2, changesFor(t, [['선생b', 'b@school.kr', '연구부']]));
    const older = t.history!.runs[1].at;
    await rollbackAcctRun(t.deps(), older);
    expect(t.history!.runs.map((r) => r.at)).toEqual(['2026-12-10T11:00:00.000Z', older]);
    expect(t.history!.runs[1].rolledBackAt).toBeDefined();
  });
});

// ---------------------------------------------------------------- 권한·계정 목록

describe('권한 받기·계정 목록', () => {
  it('71. 동의 창을 닫으면 다시 눌러 달라고', async () => {
    const call = async (): Promise<never> => {
      throw Object.assign(new Error('user_cancelled: User cancelled the flow'), {});
    };
    await expect(ensureWriteScope(call as IAcctDeps['call'])).rejects.toThrow('동의 창을 닫아');
  });

  it('72. 관리자 동의가 없으면 전역 관리자 동의를 안내', () => {
    expect(consentError(new Error('AADSTS65001: The user or administrator has not consented'))).toContain('조직을 대신하여 동의');
    expect(consentError(new Error('popup_window_error'))).toContain('팝업 차단');
  });

  it('73. 권한 받기는 쓰기 권한으로 요청', async () => {
    const seen: (string[] | undefined)[] = [];
    await ensureWriteScope((async (_m: string, _p: string, _b?: unknown, _h?: unknown, s?: string[]) => {
      seen.push(s);
      return {};
    }) as IAcctDeps['call']);
    expect(seen[0]).toEqual([USER_WRITE_SCOPE]);
  });

  it('74. 계정 목록은 다음 쪽까지 모두 읽는다', async () => {
    const pages: { [p: string]: unknown } = {};
    const call = (async (_m: string, p: string) => {
      if (p.indexOf('/users?') === 0) return { value: [user('a')], '@odata.nextLink': 'NEXT' };
      return pages[p] || { value: [user('b')] };
    }) as IAcctDeps['call'];
    const list = await loadAcctUsers(call);
    expect(list.map((u) => u.id)).toEqual(['a', 'b']);
  });
});

// ---------------------------------------------------------------- 양식

async function readBack(buf: ArrayBuffer): Promise<{ name: string; rows: string[][] }[]> {
  const wb = await loadWorkbook('양식.xlsx', buf);
  return wb.worksheets.map((w) => ({ name: w.name, rows: sheetToRows(w) }));
}

describe('양식', () => {
  it('75. 빈 양식: 머리글 + 작성 방법, 채워 올리면 그대로 읽힌다', async () => {
    const buf = await buildAcctTemplate();
    const ExcelJS = await loadExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    wb.getWorksheet(ACCT_SHEET)!.addRow(['a@school.kr', '', '', '', '연구부', '', '0123', '']);
    const back = await readBack((await wb.xlsx.writeBuffer()) as ArrayBuffer);
    expect(back.map((s) => s.name)).toEqual([ACCT_SHEET, HELP_SHEET]);
    const p = parseAcctSheets(back.filter((s) => s.name !== HELP_SHEET));
    expect(p.rows[0].set).toEqual({ department: '연구부', businessPhones: '0123' });
  });

  it('76. 지금 값 양식은 교직원만(학생·사용 중지·외부·동기화 계정 빼고) 이름순', () => {
    const list = staffAccounts([
      user('b', { displayName: '나' }),
      user('a', { displayName: '가' }),
      user('s', { userPrincipalName: '10101@school.kr' }),
      user('d', { accountEnabled: false }),
      user('x', { userPrincipalName: 'guest_gmail.com#EXT#@school.kr' }),
      user('o', { onPremisesSyncEnabled: true })
    ]);
    expect(list.map((u) => u.id)).toEqual(['a', 'b']);
  });

  it('77. 지금 값 양식을 그대로 올리면 바꿀 것이 없다', async () => {
    const users = [user('a', { businessPhones: ['0321'] }), user('b', { department: null })];
    const back = await readBack(await buildAcctTemplate(users));
    const p = buildAcctPlan(parseAcctSheets(back.filter((s) => s.name !== HELP_SHEET)), users);
    expect(p.changes).toHaveLength(0);
    expect(p.issues).toHaveLength(0);
    expect(p.same).toBe(2);
  });

  it('78. 지금 값 양식 줄 모양', () => {
    const rows = acctTemplateRows([user('a', { mail: null })]);
    expect(rows[0]).toEqual(ACCT_HEADERS.slice(0, 8));
    expect(rows[1]).toEqual(['a@school.kr', '', '', '선생a', '교무부', '교사', '100', '본관 교무실']);
    expect(acctTemplateRows([user('a', { mail: null, manager: null })])[1]).toEqual(['a@school.kr', '', '', '선생a', '교무부', '교사', '100', '본관 교무실', '']);
  });
});

// ---------------------------------------------------------------- 테스트 주소 안전장치

describe('테스트 주소 안전장치: 계정 정보', () => {
  const G = 'https://graph.microsoft.com/v1.0';
  const g = new TestGuard(async <T,>(p: string): Promise<T> => {
    if (p.indexOf('/me?') === 0) return { id: 'ME', mail: 'admin@school.kr', userPrincipalName: 'admin@school.kr' } as unknown as T;
    throw Object.assign(new Error('404'), { status: 404 });
  });

  it('79. 내 계정 PATCH는 통과', async () => {
    const r = await g.check('PATCH', `${G}/users/ME`, { department: 'x' });
    expect(r.kind).toBe('pass');
  });

  it('80. 다른 선생님 계정 PATCH는 막는다', async () => {
    await expect(g.check('PATCH', `${G}/users/OTHER`, { department: 'x' })).rejects.toThrow();
  });
});

// ---------------------------------------------------------------- 1차 검토 뒤 보탠 상황

describe('1차 검토 반영', () => {
  it('81. 빈 칸은 지우기를 고르면 빈 칸 값을 지운다', () => {
    const rows = [H, ['선생a', 'a@school.kr', '교무부', '', '100', '본관 교무실']];
    const keep = planFor(rows, [user('a')]);
    expect(keep.changes).toHaveLength(0);
    expect(keep.keptBlank).toBe(1);
    const clear = buildAcctPlan(parse(rows), [user('a')], { blankClears: true });
    expect(clear.changes[0].after).toEqual({ jobTitle: '' });
  });

  it('82. 빈 칸 지우기여도 칸(열)이 없는 항목은 그대로', () => {
    const p = buildAcctPlan(parse([['메일', '부서'], ['a@school.kr', '']]), [user('a')], { blankClears: true });
    expect(p.changes[0].after).toEqual({ department: '' });
  });

  it('83. 엑셀에 없는 교직원 계정 목록(학생·게스트·사용 중지 빼고)', () => {
    const users = [user('a'), user('b'), user('s', { userPrincipalName: '10101@school.kr', mail: '10101@school.kr' }), user('d', { accountEnabled: false })];
    const p = planFor([H, ['선생a', 'a@school.kr', '연구부']], users);
    expect(p.missing.map((m) => m.mail)).toEqual(['b@school.kr']);
  });

  it('84. 오류로 빠진 줄의 선생님은 엑셀에 없는 분으로 세지 않는다', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '가'.repeat(70)], ['선생b', 'b@school.kr', '연구부']], [user('a'), user('b')]);
    expect(p.missing).toHaveLength(0);
  });

  it('85. 게스트 계정은 오류', () => {
    const p = planFor([H, ['손님', 'g@gmail.com', '연구부']], [user('g', { mail: 'g@gmail.com', userPrincipalName: 'g_gmail.com#EXT#@school.kr' })]);
    expect(errs(p)[0]).toContain('게스트');
  });

  it('86. 숨긴 줄은 건너뛰고 알려 준다', () => {
    const p = parseAcctSheets([{ name: ACCT_SHEET, rows: [H, ['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']], hidden: [2] }]);
    expect(p.rows.map((r) => r.mail)).toEqual(['a@school.kr']);
    expect(warns(p)[0]).toContain('숨긴 줄 1개');
  });

  it('87. 전각 빼기·줄표·ㅡ도 지우기로 본다', () => {
    const p = parse([H, ['선생a', 'a@school.kr', '－', '—', 'ㅡ', '-']]);
    expect(p.rows[0].set).toEqual({ department: '', jobTitle: '', businessPhones: '', officeLocation: '' });
  });

  it('88. 전각 숫자·영문은 반각으로', () => {
    const p = parse([H, ['선생a', 'a@school.kr', '', '', '２０１', '']]);
    expect(p.rows[0].set.businessPhones).toBe('201');
  });

  it('89. 수식 오류 칸은 오류', () => {
    const p = parse([H, ['선생a', 'a@school.kr', '#REF!'], ['선생b', 'b@school.kr', '[object Object]']]);
    expect(errs(p)).toHaveLength(2);
    expect(p.rows).toHaveLength(0);
  });

  it('90. 내선이 여러 개면 경고하고, 되돌릴 때 모두 되살린다', async () => {
    const t = new FakeTenant([user('a', { businessPhones: ['200', '300'] })]);
    const ch = changesFor(t, [['선생a', 'a@school.kr', '', '', '201']]);
    expect(ch[0].warnings.join()).toContain('2개');
    await applyAcctPlan(t.deps(), ch);
    expect(t.users.a.businessPhones).toEqual(['201']);
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(t.users.a.businessPhones).toEqual(['200', '300']);
  });

  it('91. 기록이 넘치면 되돌린·테스트 기록부터 지우고 되돌릴 수 있는 기록은 남긴다', () => {
    const mk = (i: number, o: Partial<IAcctRun>): IAcctRun => ({ at: `2026-11-${10 + i}T00:00:00Z`, by: 'x', byMail: 'x', status: 'done', items: [{ userId: 'a', mail: 'a', name: 'a', before: valuesOf(user('a')), after: {}, result: 'ok' }], ...o });
    const list: IAcctRun[] = [];
    for (let i = 19; i >= 0; i--) list.push(mk(i, i < 2 ? {} : { rolledBackAt: 'x' }));
    const out = trimRuns([mk(25, {})].concat(list, [mk(0, { at: '2026-10-01T00:00:00Z' })]));
    expect(out).toHaveLength(20);
    expect(out.filter((r) => !r.rolledBackAt)).toHaveLength(4);
  });

  it('92. 내 진행 기록 뒤에 있는 남의 진행 기록도 막는다', () => {
    const now = Date.parse('2026-12-10T10:00:00Z');
    const r = othersRunning(
      [
        { at: '2026-12-10T09:59:00Z', by: '나', byMail: 'admin@school.kr', status: 'running', items: [] },
        { at: '2026-12-10T09:58:00Z', by: '다른', byMail: 'other@school.kr', status: 'running', items: [] }
      ],
      'admin@school.kr',
      now
    );
    expect(r && r.by).toBe('다른');
  });

  it('93. 옛 기록을 남이 되돌리는 중이면 되돌리기 시작 때부터 30분 막는다', () => {
    const now = Date.parse('2026-12-10T10:00:00Z');
    const run: IAcctRun = { at: '2026-12-01T00:00:00Z', by: '나', byMail: 'admin@school.kr', status: 'done', rollingBack: true, rollStartedAt: '2026-12-10T09:55:00Z', rollBy: 'other@school.kr', items: [] };
    expect(othersRunning([run], 'admin@school.kr', now)).toBeDefined();
    expect(othersRunning([{ ...run, rollStartedAt: '2026-12-10T09:00:00Z' }], 'admin@school.kr', now)).toBeUndefined();
  });

  it('94. 운영 기록을 테스트 주소에서 되돌리면 다른 분은 건드리지 않는다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    const r = await rollbackAcctRun(t.deps({ test: true }), t.history!.runs[0].at);
    expect(r.simulated).toBe(1);
    expect(t.users.a.department).toBe('연구부');
  });

  it('95. 역할이 없으면 바꾸기 전에 멈춘다(내 계정에 같은 값으로 시험)', async () => {
    const calls: string[] = [];
    const call = (async (m: string, p: string, b?: unknown) => {
      calls.push(`${m} ${p} ${JSON.stringify(b || '')}`);
      if (m === 'GET') return user('me', { department: '교무부' });
      throw Object.assign(new Error('Insufficient privileges'), { status: 403 });
    }) as IAcctDeps['call'];
    await expect(ensureWriteScope(call)).rejects.toThrow('역할이 없거나');
    expect(calls[1]).toContain('"department":"교무부"');
  });

  it('96. 역할 확인은 학교 서버 동기화 계정이면 건너뛴다', async () => {
    let patched = false;
    const call = (async (m: string) => {
      if (m === 'PATCH') patched = true;
      return user('me', { onPremisesSyncEnabled: true });
    }) as IAcctDeps['call'];
    await ensureWriteScope(call);
    expect(patched).toBe(false);
  });

  it('97. 다른 분은 됐는데 403이면 관리자 계정 안내', () => {
    expect(patchError({ status: 403 }, true)).toContain('관리자 역할이 있어');
    expect(patchError({ status: 401 })).toContain('로그인이 만료');
  });

  it('98. 10명마다 중간 기록을 남긴다', async () => {
    const list = Array.from({ length: 12 }, (_, i) => user(`u${i}`));
    const t = new FakeTenant(list);
    const states: number[] = [];
    const d = t.deps();
    const save = d.saveHistory;
    d.saveHistory = async (h) => {
      states.push(h.runs[0].items.filter((i) => i.result).length);
      await save(h);
    };
    await applyAcctPlan(d, changesFor(t, list.map((u) => [u.displayName, `${u.id}@school.kr`, '연구부'])));
    expect(states.length).toBeGreaterThanOrEqual(3);
    expect(states.some((n) => n >= 10 && n < 12)).toBe(true);
  });

  it('99. 건너뛴 분이 있으면 되돌림 표시를 하지 않아, 뒤 기록을 먼저 되돌린 뒤 다시 되돌릴 수 있다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']]);
    const first = t.history!.runs[0].at;
    await applyAcctPlan(t.deps({ now: () => new Date('2026-12-10T11:00:00Z') }), changesFor(t, [['선생a', 'a@school.kr', '학생부']]));
    const r1 = await rollbackAcctRun(t.deps(), first);
    expect(r1.skipped).toBe(1);
    expect(t.history!.runs.find((r) => r.at === first)!.rolledBackAt).toBeUndefined();
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(t.users.a.department).toBe('연구부');
    const r2 = await rollbackAcctRun(t.deps(), first);
    expect(r2.ok).toBe(1);
    expect(t.users.a.department).toBe('교무부');
  });

  it('100. 동의 오류 판정이 너무 넓지 않다(일반 오류는 동의 안내가 아님)', () => {
    expect(consentError(new Error('administrator mailbox not found'))).not.toContain('조직을 대신하여');
    expect(consentError(new Error('interaction_in_progress'))).toContain('창이 뜨지 않았습니다');
  });
});

describe('2차 검토 반영', () => {
  it('101. 가운뎃점(ㆍ)·원문자·로마 숫자는 그대로 쓴다', () => {
    const p = parse([H, ['선생a', 'a@school.kr', '교육ㆍ연구부', 'Ⅱ팀장', '', '① 교무실']]);
    expect(p.rows[0].set).toEqual({ department: '교육ㆍ연구부', jobTitle: 'Ⅱ팀장', officeLocation: '① 교무실' });
  });

  it('102. 되돌리면 원래 글자(겹친 공백 포함) 그대로 돌아온다', async () => {
    const t = await appliedTenant([['선생a', 'a@school.kr', '연구부']], [user('a', { department: '교무  부ㆍ기획' })]);
    await rollbackAcctRun(t.deps(), t.history!.runs[0].at);
    expect(t.users.a.department).toBe('교무  부ㆍ기획');
  });

  it('103. 휴대전화·개인 연락처 칸은 내선으로 쓰지 않는다', () => {
    expect(headerField('휴대전화')).toBeUndefined();
    expect(headerField('개인 전화')).toBeUndefined();
    expect(headerField('사무실 전화')).toBe('businessPhones');
    const p = parse([['메일', '부서', '휴대전화'], ['a@school.kr', '연구부', '010-1111-2222']]);
    expect(p.fields).toEqual(['department']);
  });

  it('104. 숨긴 줄의 선생님은 엑셀에 없는 분으로 세지 않는다', () => {
    const parsed = parseAcctSheets([{ name: ACCT_SHEET, rows: [H, ['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '연구부']], hidden: [2] }]);
    expect(buildAcctPlan(parsed, [user('a'), user('b')]).missing).toHaveLength(0);
  });

  it('105. 빈 칸 지우기에서 칸이 모두 빈 줄은 경고', () => {
    const p = buildAcctPlan(parse([H, ['선생a', 'a@school.kr', '', '', '', '']]), [user('a')], { blankClears: true });
    expect(p.changes[0].warnings.join()).toContain('모두 지워집니다');
  });

  it('106. 끝나지 않은 기록을 되돌리면 끝난 기록이 되어 잠금이 풀린다', async () => {
    const t = new FakeTenant([user('a')]);
    t.users.a.department = '연구부';
    t.history = { runs: [{ at: '2026-12-10T09:50:00Z', by: '다른', byMail: 'other@school.kr', status: 'running', items: [{ userId: 'a', mail: 'a@school.kr', name: 'a', before: valuesOf(user('a')), after: { department: '연구부' } }] }] };
    // 남이 30분 안에 시작한 기록이라 먼저 막힌다
    await expect(rollbackAcctRun(t.deps(), '2026-12-10T09:50:00Z')).rejects.toThrow('진행 중');
    await rollbackAcctRun(t.deps({ now: () => new Date('2026-12-10T10:30:00Z') }), '2026-12-10T09:50:00Z');
    expect(t.history!.runs[0].status).toBe('done');
    expect(othersRunning(t.history!.runs, 'x@school.kr', Date.parse('2026-12-10T10:31:00Z'))).toBeUndefined();
  });

  it('107. 동의 오류는 로그인 만료로 안내하지 않는다', () => {
    expect(patchError({ status: 400, message: 'consent_required' })).not.toContain('로그인이 만료');
    expect(consentError(new Error('user_cancelled'))).toContain('전역 관리자가 먼저');
  });

  it('108. 내선 여러 개를 지우면 모두 지워진다고 알린다', () => {
    const p = planFor([H, ['선생a', 'a@school.kr', '', '', '-']], [user('a', { businessPhones: ['1', '2'] })]);
    expect(p.changes[0].warnings.join()).toContain('모두 지워집니다');
  });
});

// 타입만 쓰는 import가 지워지지 않게
export type _T = AcctValues;

describe('1.93.0 검토 2회차: 예전·새 머리글', () => {
  test('예전 양식(이름·직책·내선)과 새 양식(이름(확인용)·직함·사무실 전화) 모두 읽음', () => {
    expect(['이름', '메일', '부서', '직책', '내선', '사무실'].map(headerField)).toEqual(['name', 'mail', 'department', 'jobTitle', 'businessPhones', 'officeLocation']);
    expect(['이름(확인용)', '직함', '사무실 전화', '성', '이름(성 빼고)', '표시 이름'].map(headerField)).toEqual(['name', 'jobTitle', 'businessPhones', 'surname', 'givenName', 'displayName']);
  });
});

describe('1.96.0 관리자(매니저) 칸', () => {
  const HM = ['메일', '부서', '관리자(매니저)'];
  const mgr = (u: IAcctUser): IAcctUser['manager'] => ({ id: u.id, mail: u.mail, userPrincipalName: u.userPrincipalName, displayName: u.displayName });
  const tenant = (): FakeTenant => {
    const boss = user('boss', { manager: null });
    const boss2 = user('boss2', { manager: null });
    return new FakeTenant([boss, boss2, user('a', { manager: mgr(boss) }), user('b', { manager: null }), user('c', { manager: undefined })]);
  };
  const plan = (t: FakeTenant, rows: string[][]): ReturnType<typeof buildAcctPlan> => buildAcctPlan(parse([HM].concat(rows)), Object.keys(t.users).map((k) => t.users[k]));
  test('머리글: 관리자·매니저·상사 모두 관리자 칸', () => {
    expect(['관리자(매니저)', '관리자', '매니저', '상사', 'Manager', '관리자 메일'].map(headerField)).toEqual(['manager', 'manager', 'manager', 'manager', 'manager', 'manager']);
  });
  test('바꾸기·되돌리기: PATCH가 아니라 manager 연결, 되돌리면 예전 관리자로', async () => {
    const t = tenant();
    const p = plan(t, [['a@school.kr', '', 'BOSS2@school.kr'], ['b@school.kr', '', 'boss@school.kr']]);
    expect(errs(p)).toEqual([]);
    expect(p.changes.map((c) => c.after)).toEqual([{ manager: 'boss2@school.kr' }, { manager: 'boss@school.kr' }]);
    const r = await applyAcctPlan(t.deps(), p.changes);
    expect(r.ok).toBe(2);
    expect(t.patches).toHaveLength(0);
    expect(t.users.a.manager && t.users.a.manager.id).toBe('boss2');
    expect(t.users.b.manager && t.users.b.manager.id).toBe('boss');
    const back = await rollbackAcctRun(t.deps(), r.run.at);
    expect(back.ok).toBe(2);
    expect(t.users.a.manager && t.users.a.manager.id).toBe('boss');
    expect(t.users.b.manager).toBeNull();
  });
  test("'-'는 관리자 지우기, 없던 분은 바꿀 것 없음", async () => {
    const t = tenant();
    const p = plan(t, [['a@school.kr', '', '-'], ['b@school.kr', '', '-']]);
    expect(p.changes.map((c) => c.mail)).toEqual(['a@school.kr']);
    expect(p.same).toBe(1);
    await applyAcctPlan(t.deps(), p.changes);
    expect(t.managerCalls).toEqual([{ method: 'DELETE', id: 'a', to: undefined }]);
    expect(t.users.a.manager).toBeNull();
  });
  test('없는 계정·자기 자신·메일 모양 아님·학생은 관리자 칸만 건너뜀, 관리자를 못 읽은 분은 한 번에 알림', () => {
    const t = tenant();
    t.users.s = user('s', { userPrincipalName: '24_10101@school.kr', mail: '24_10101@school.kr' });
    const p = plan(t, [['a@school.kr', '부서a', 'nobody@school.kr'], ['b@school.kr', '', 'b@school.kr'], ['c@school.kr', '교무부2', 'boss@school.kr'], ['boss@school.kr', '', '홍길동'], ['boss2@school.kr', '', '24_10101@school.kr']]);
    expect(errs(p)).toEqual([]);
    const w = warns(p).join('\n');
    expect(w).toContain('nobody@school.kr 계정을 Microsoft 365에서 찾지 못했습니다');
    expect(w).toContain('자기 자신');
    expect(w).toContain("'홍길동'은(는) 메일 주소 모양이 아니라");
    expect(w).toContain('학생 계정입니다');
    expect(w).toContain('1명의 관리자 칸은 바꾸지 않습니다');
    // 이 화면에 없는 단추를 누르라고 하지 않는다(M3T-4)
    expect(w).toContain('이 화면을 나갔다 다시 들어와');
    expect(w).not.toContain('다시 읽기');
    expect(p.changes.map((c) => [c.mail, c.after])).toEqual([['a@school.kr', { department: '부서a' }], ['c@school.kr', { department: '교무부2' }]]);
  });
  test('로그인 주소로 적어도 같은 사람이면 바꾸지 않고, 다르면 메일 모양으로 기록해 확인·되돌리기가 맞음', async () => {
    const t = tenant();
    t.users.boss2 = { ...t.users.boss2, userPrincipalName: 'b2.upn@school.kr', mail: 'boss2@school.kr' };
    t.users.boss = { ...t.users.boss, userPrincipalName: 'boss.upn@school.kr' };
    const p = plan(t, [['a@school.kr', '', 'BOSS.UPN@school.kr'], ['b@school.kr', '', 'b2.upn@school.kr']]);
    expect(p.same).toBe(1);
    expect(p.changes.map((c) => c.after)).toEqual([{ manager: 'boss2@school.kr' }]);
    const r = await applyAcctPlan(t.deps(), p.changes);
    expect(r.ok).toBe(1);
    expect(r.unverified).toBe(0);
    const back = await rollbackAcctRun(t.deps(), r.run.at);
    expect(back.ok).toBe(1);
    expect(t.users.b.manager).toBeNull();
  });
  test('다른 칸은 바뀌고 관리자만 실패하면 일부 성공, 되돌리기에 다른 칸도 남음. 빈 칸 지우기는 관리자를 지우지 않음', async () => {
    const t = tenant();
    const p = plan(t, [['a@school.kr', '새부서', 'boss2@school.kr']]);
    const call = t.call;
    t.call = async <T,>(m: string, path: string, b?: unknown, h?: Record<string, string>, sc?: string[]): Promise<T> => {
      if (/manager/.test(path) && m !== 'GET') throw Object.assign(new Error('x'), { status: 400 });
      return call<T>(m, path, b, h, sc);
    };
    const r = await applyAcctPlan(t.deps(), p.changes);
    expect(r.partial).toBe(1);
    expect(r.run.items[0].error).toContain('관리자(매니저)를 바꾸지 못했습니다');
    // eslint-disable-next-line require-atomic-updates
    t.call = call;
    const back = await rollbackAcctRun(t.deps(), r.run.at);
    expect(back.ok).toBe(1);
    expect(t.users.a.department).toBe('교무부');
    const p2 = buildAcctPlan(parse([HM, ['a@school.kr', '', '']]), Object.keys(t.users).map((k) => t.users[k]), { blankClears: true });
    expect(p2.changes.map((c) => Object.keys(c.after))).toEqual([['department']]);
  });
  test('관리자를 못 읽은 지금 값 양식에는 관리자 칸이 없음', () => {
    const rows = acctTemplateRows([user('x'), user('y', { manager: null })]);
    expect(rows[0]).not.toContain('관리자(매니저)');
    expect(rows[1]).toHaveLength(8);
  });
  test('테스트 주소: 관리자는 누구 계정이든 바꾸지 않음', async () => {
    const t = tenant();
    t.meId = 'a';
    const p = plan(t, [['a@school.kr', '', 'boss2@school.kr']]);
    const r = await applyAcctPlan(t.deps({ test: true }), p.changes);
    expect(r.simulated).toBe(1);
    expect(t.managerCalls).toHaveLength(0);
  });
  test('지금 값 양식에 관리자 메일, 관리자를 한꺼번에 읽기(쪽 넘김)', async () => {
    const t = tenant();
    delete t.users.c;
    const rows = acctTemplateRows(Object.keys(t.users).map((k) => t.users[k]));
    expect(rows[0][8]).toBe('관리자(매니저)');
    expect(rows.find((r) => r[0] === 'a@school.kr')![8]).toBe('boss@school.kr');
    const calls: string[] = [];
    const call = async <T,>(m: string, path: string): Promise<T> => {
      calls.push(path);
      if (path.indexOf('$expand=manager') >= 0) {
        if (path.indexOf('page2') >= 0) return { value: [{ id: 'y', manager: { id: 'x', mail: 'X@s.kr' } }] } as unknown as T;
        return { value: [{ id: 'x' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users?page2&$expand=manager' } as unknown as T;
      }
      return { value: [user('x'), user('y')] } as unknown as T;
    };
    const list = await loadAcctUsers(call);
    expect(list.map((u) => u.manager === null ? 'none' : u.manager ? u.manager.mail : 'unknown')).toEqual(['none', 'X@s.kr']);
    expect(valuesOf(list[1]).manager).toBe('x@s.kr');
    const bad = await loadAcctUsers(async <T,>(m: string, path: string): Promise<T> => {
      if (path.indexOf('$expand') >= 0) throw new Error('no');
      return { value: [user('x')] } as unknown as T;
    });
    expect(bad[0].manager).toBeUndefined();
  });
});

describe('E-2 기록 병합 저장: 계정 정보 바꾸기 중 다른 관리자 기록을 지우지 않는다', () => {
  const other: IAcctRun = { at: '2026-12-10T09:00:00.000Z', by: '다른관리자', byMail: 'other@school.kr', status: 'done', items: [] };
  const sneak = (t: FakeTenant, d: ReturnType<FakeTenant['deps']>): void => {
    const call = d.call;
    let done = false;
    d.call = async (m, p, b, h, sc) => {
      if (m === 'PATCH' && !done) {
        done = true;
        t.history = { runs: [other].concat(t.history ? t.history.runs : []) };
      }
      return call(m, p, b, h, sc);
    };
  };
  it('mergeRun은 같은 at을 그 자리에서 바꾸고 없으면 앞에 넣는다', () => {
    const mine: IAcctRun = { ...other, at: '2026-12-10T10:00:00.000Z', status: 'running' };
    expect(mergeRun([other, mine], { ...mine, status: 'done' }).map((r) => r.status)).toEqual(['done', 'done']);
    expect(mergeRun([other], mine).map((r) => r.at)).toEqual([mine.at, other.at]);
  });
  it('바꾸기 끝 저장에 그사이 저장된 다른 기록이 남는다', async () => {
    const t = new FakeTenant([user('a'), user('b')]);
    const d = t.deps();
    sneak(t, d);
    const r = await applyAcctPlan(d, changesFor(t, [['선생a', 'a@school.kr', '연구부'], ['선생b', 'b@school.kr', '', '부장']]));
    expect(t.history!.runs.map((x) => x.at)).toContain(other.at);
    expect(t.history!.runs.find((x) => x.at === r.run.at)!.status).toBe('done');
  });
  it('되돌리기 끝 저장도 그사이 저장된 다른 기록을 남긴다', async () => {
    const t = new FakeTenant([user('a')]);
    const r0 = await applyAcctPlan(t.deps(), changesFor(t, [['선생a', 'a@school.kr', '연구부']]));
    const d = t.deps();
    sneak(t, d);
    const r = await rollbackAcctRun(d, r0.run.at);
    expect(r.ok).toBe(1);
    expect(t.history!.runs.map((x) => x.at)).toContain(other.at);
    expect(t.history!.runs.find((x) => x.at === r0.run.at)!.rolledBackAt).toBeTruthy();
  });
});
