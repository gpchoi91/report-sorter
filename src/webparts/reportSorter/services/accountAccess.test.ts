// 선생님 계정 그룹·라이선스 바꾸기(1.86.0) 오류 상황 시험
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { ACCT_HEADERS, IAcctDeps, IAcctHistory, IAcctUser, acctTemplateRows, applyAcctPlan, buildAcctPlan, headerField, parseAcctSheets, rollbackAcctRun, samePlan, needsAccess } from './accountSync';
import {
  IAccessData,
  IAcctGroup,
  ILicState,
  accessCells,
  accessError,
  directLicenses,
  findGroup,
  findSku,
  groupBlock,
  groupLicenses,
  indexGroups,
  loadAccess,
  loadSkuList,
  planAccess,
  skuLeft,
  splitList
} from './m365Ops';
import { ISaSku } from './studentAccounts';

const OLD6 = ['이름', '메일', '부서', '직책', '내선', '사무실'];
const HEAD = OLD6.slice(0, 6).concat(['그룹', '라이선스', '처음 그룹', '처음 라이선스']);
const HEAD_NOBASE = OLD6.slice(0, 6).concat(['그룹', '라이선스']);
const errs = (p: { issues: { level: string; text: string }[] }): string[] => p.issues.filter((x) => x.level === 'error').map((x) => x.text);
const warns = (p: { issues: { level: string; text: string }[] }): string[] => p.issues.filter((x) => x.level === 'warn').map((x) => x.text);

const SKUS: ISaSku[] = [
  { skuId: 'sku-a1', skuPartNumber: 'STANDARDWOFFPACK_FACULTY', enabled: 100, consumed: 98 },
  { skuId: 'sku-a3', skuPartNumber: 'M365EDU_A3_FACULTY', enabled: 10, consumed: 10 },
  { skuId: 'sku-x', skuPartNumber: 'POWER_BI_STANDARD', enabled: 1000, consumed: 1 }
];

const G = (id: string, name: string, o: Partial<IAcctGroup> = {}): IAcctGroup => ({ id, displayName: name, securityEnabled: true, mailEnabled: false, groupTypes: [], ...o });
const GROUPS: IAcctGroup[] = [
  G('g-staff', '교직원', { mail: 'staff@school.kr', groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'] }),
  G('g-1', '1학년부'),
  G('g-2', '2학년부'),
  G('g-dyn', '자동 그룹', { groupTypes: ['DynamicMembership'], membershipRule: 'x' }),
  G('g-sync', '서버 그룹', { onPremisesSyncEnabled: true }),
  G('g-dl', '안내 메일', { mailEnabled: true, securityEnabled: false, mail: 'dl@school.kr' }),
  G('g-role', '관리자 그룹', { isAssignableToRole: true }),
  G('g-class', '1-1 국어', { groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false, resourceProvisioningOptions: ['Team'], creationOptions: ['classAssignments', 'ExchangeProvisioningFlags:461'] }),
  G('g-dupA', '연구부', { mail: 'research1@school.kr' }),
  G('g-dupB', '연구부', { mail: 'research2@school.kr' }),
  G('g-dupC', '동명', {}),
  G('g-dupD', '동명', {})
];

function user(id: string, o: Partial<IAcctUser> = {}): IAcctUser {
  return {
    id,
    displayName: `선생${id}`,
    mail: `${id}@school.kr`,
    userPrincipalName: `${id}@school.kr`,
    department: '교무부',
    jobTitle: '교사',
    businessPhones: ['100'],
    officeLocation: '교무실',
    accountEnabled: true,
    usageLocation: 'KR',
    assignedLicenses: [{ skuId: 'sku-a1', disabledPlans: ['p1'] }],
    licenseAssignmentStates: [{ skuId: 'sku-a1', assignedByGroup: null, disabledPlans: ['p1'], state: 'Active' }],
    ...o
  };
}

/** 가짜 M365: 사용자·그룹 회원·라이선스를 기억한다 */
class Fake {
  public users: { [id: string]: IAcctUser } = {};
  public members: { [gid: string]: string[] } = {};
  public owners: { [gid: string]: string[] } = {};
  public groups = GROUPS.slice();
  public skus = SKUS.map((s) => ({ ...s }));
  public log: string[] = [];
  public history: IAcctHistory | undefined;
  /** 'POST /groups/g-1' 처럼 시작하는 요청을 실패시킨다 */
  public fail: { [prefix: string]: { status: number; message?: string } } = {};
  public meId = 'me';
  constructor(list: IAcctUser[], mem: { [uid: string]: string[] } = {}) {
    list.forEach((u) => (this.users[u.id] = JSON.parse(JSON.stringify(u))));
    Object.keys(mem).forEach((uid) => mem[uid].forEach((g) => (this.members[g] = (this.members[g] || []).concat([uid]))));
  }
  public groupsOf(uid: string): string[] {
    return Object.keys(this.members).filter((g) => this.members[g].indexOf(uid) >= 0).sort();
  }
  public lic(uid: string): string[] {
    return (this.users[uid].assignedLicenses || []).map((l) => l.skuId).sort();
  }
  public deps(o: Partial<IAcctDeps> = {}): IAcctDeps {
    return {
      call: this.call,
      loadHistory: async () => (this.history ? JSON.parse(JSON.stringify(this.history)) : undefined),
      saveHistory: async (h) => {
        this.history = JSON.parse(JSON.stringify(h));
      },
      me: { id: this.meId, name: '관리자', mail: 'admin@school.kr' },
      test: false,
      sleep: async () => undefined,
      now: () => new Date('2026-12-11T10:00:00Z'),
      ...o
    };
  }
  public call = async <T,>(method: string, path: string, body?: unknown): Promise<T> => {
    const line = `${method} ${path}`;
    this.log.push(line);
    const f = Object.keys(this.fail).find((k) => line.indexOf(k) === 0);
    if (f) throw Object.assign(new Error(this.fail[f].message || 'x'), { status: this.fail[f].status });
    const r = (v: unknown): T => v as T;
    if (method === 'GET' && path.indexOf('/users?') === 0) return r({ value: Object.keys(this.users).map((k) => this.users[k]) });
    if (method === 'GET' && path.indexOf('/groups?') === 0) return r({ value: this.groups });
    if (method === 'GET' && path.indexOf('/subscribedSkus') === 0)
      return r({ value: this.skus.map((s) => ({ skuId: s.skuId, skuPartNumber: s.skuPartNumber, consumedUnits: s.consumed, prepaidUnits: { enabled: s.enabled }, capabilityStatus: 'Enabled' })) });
    let m = /^\/users\/([^/?]+)\/memberOf/.exec(path);
    if (m) return r({ value: this.groupsOf(decodeURIComponent(m[1])).map((id) => ({ id })) });
    m = /^\/groups\/([^/]+)\/owners/.exec(path);
    if (m) return r({ value: (this.owners[m[1]] || []).map((id) => ({ id })) });
    m = /^\/groups\/([^/]+)\/members\/\$ref$/.exec(path);
    if (m && method === 'POST') {
      const uid = String((body as { '@odata.id': string })['@odata.id']).split('/').pop() as string;
      const l = (this.members[m[1]] = this.members[m[1]] || []);
      if (l.indexOf(uid) >= 0) throw Object.assign(new Error('One or more added object references already exist'), { status: 400 });
      l.push(uid);
      return r(undefined);
    }
    m = /^\/groups\/([^/]+)\/members\/([^/]+)\/\$ref$/.exec(path);
    if (m && method === 'DELETE') {
      const l = this.members[m[1]] || [];
      const i = l.indexOf(m[2]);
      if (i < 0) throw Object.assign(new Error('nf'), { status: 404 });
      l.splice(i, 1);
      return r(undefined);
    }
    m = /^\/users\/([^/?]+)\/assignLicense$/.exec(path);
    if (m) {
      const u = this.users[m[1]];
      const b = body as { addLicenses: { skuId: string; disabledPlans: string[] }[]; removeLicenses: string[] };
      b.addLicenses.forEach((a) => {
        const sku = this.skus.find((s) => s.skuId === a.skuId);
        const freed = b.removeLicenses.length;
        if (sku && sku.consumed - freed >= sku.enabled) throw Object.assign(new Error('Subscription has no more available licenses'), { status: 400 });
        if (!u.usageLocation) throw Object.assign(new Error('invalid usage location'), { status: 400 });
      });
      let l = (u.assignedLicenses || []).filter((x) => b.removeLicenses.indexOf(x.skuId) < 0);
      (u.assignedLicenses || []).filter((x) => b.removeLicenses.indexOf(x.skuId) >= 0).forEach((x) => {
        const sku = this.skus.find((s) => s.skuId === x.skuId);
        if (sku) sku.consumed--;
      });
      b.addLicenses.forEach((a) => {
        const sku = this.skus.find((s) => s.skuId === a.skuId);
        if (sku) sku.consumed++;
        l = l.filter((x) => x.skuId !== a.skuId).concat([{ skuId: a.skuId, disabledPlans: a.disabledPlans }]);
      });
      u.assignedLicenses = l;
      const byGroup = (u.licenseAssignmentStates || []).filter((s) => !!s.assignedByGroup);
      u.licenseAssignmentStates = (l.map((x) => ({ skuId: x.skuId, assignedByGroup: null, disabledPlans: x.disabledPlans || [] })) as ILicState[]).concat(byGroup);
      return r(undefined);
    }
    m = /^\/users\/([^/?]+)/.exec(path);
    if (m) {
      const u = this.users[decodeURIComponent(m[1])];
      if (method === 'GET') return r(JSON.parse(JSON.stringify(u)));
      if (method === 'PATCH') {
        Object.assign(u, body);
        return r(undefined);
      }
    }
    if (method === 'GET' && path.indexOf('/me') === 0) return r({ id: this.meId });
    throw new Error(`안 다룬 요청 ${line}`);
  };
  public async access(ids?: string[]): Promise<IAccessData> {
    return loadAccess(this.call, ids || Object.keys(this.users));
  }
}

const sheetOf = (rows: string[][]): ReturnType<typeof parseAcctSheets> => parseAcctSheets([{ name: '선생님 계정 정보', rows: [HEAD].concat(rows) }]);
/** 이름·메일·부서·직책·내선·사무실·그룹·라이선스 */
const row = (id: string, groups: string, lic: string): string[] => [`선생${id}`, `${id}@school.kr`, '', '', '', '', groups, lic];

/** 지금 값을 채운 양식처럼 '처음' 칸을 지금 값으로 채워 계획(8칸 줄만) */
async function planOf(f: Fake, rows: string[][], meId?: string): Promise<ReturnType<typeof buildAcctPlan>> {
  const access = await f.access();
  const idx = indexGroups(access.groups);
  const filled = rows.map((r) => {
    if (r.length !== 8) return r;
    const u = f.users[r[1].split('@')[0]];
    const c = u ? accessCells(u, access, idx) : { groups: '', licenses: '' };
    return r.concat([c.groups, c.licenses]);
  });
  return buildAcctPlan(sheetOf(filled), Object.keys(f.users).map((k) => f.users[k]), { access, meId });
}

// ---------------------------------------------------------------- 칸 읽기

describe('그룹·라이선스 칸 읽기', () => {
  it('1. 머리글 그룹·라이선스 이름 여러 가지', () => {
    ['그룹', '소속 그룹', '그룹(팀)', 'Groups'].forEach((h) => expect(headerField(h)).toBe('groups'));
    ['라이선스', '라이센스', 'License'].forEach((h) => expect(headerField(h)).toBe('licenses'));
    expect(headerField('참고(앱이 바꾸지 않는 그룹·라이선스)')).toBeUndefined();
  });
  it('2. 쉼표·세미콜론·줄바꿈·전각 쉼표로 나누고 겹친 이름은 한 번', () => {
    expect(splitList('교직원, 1학년부;2학년부\n교직원，3학년부')).toEqual(['교직원', '1학년부', '2학년부', '3학년부']);
  });
  it('3. 빈 칸은 그대로(목록 없음), - 는 모두 빼기([])', () => {
    const p = sheetOf([row('a', '', '-'), row('b', '-', '')]);
    expect(p.rows[0].groups).toBeUndefined();
    expect(p.rows[0].licenses).toEqual([]);
    expect(p.rows[1].groups).toEqual([]);
  });
  it('4. 그룹·라이선스 칸만 있어도 올릴 수 있다', () => {
    const p = parseAcctSheets([{ name: 's', rows: [['메일', '그룹'], ['a@school.kr', '교직원']] }]);
    expect(errs(p)).toEqual([]);
    expect(p.access).toEqual(['groups']);
    expect(needsAccess(p)).toBe(true);
  });
  it('5. 그룹 칸이 두 개면 오류', () => {
    const p = parseAcctSheets([{ name: 's', rows: [['메일', '그룹', '소속 그룹'], ['a@school.kr', 'x', 'y']] }]);
    expect(errs(p).join()).toContain("'그룹' 칸이 2개");
  });
  it('6. 수식 오류 칸은 그 줄을 뺀다', () => {
    const p = sheetOf([row('a', '#REF!', '')]);
    expect(errs(p).join()).toContain('그룹 칸이 수식 오류');
    expect(p.rows).toHaveLength(0);
  });
  it('7. 그룹 칸이 다 빈 엑셀은 그룹을 읽지 않는다', () => {
    expect(needsAccess(sheetOf([row('a', '', '')]))).toBe(false);
  });
  it('8. 줄 안의 - 조각은 이름으로 보지 않는다', () => {
    expect(sheetOf([row('a', '교직원, -', '')]).rows[0].groups).toEqual(['교직원']);
  });
});

// ---------------------------------------------------------------- 그룹 판정·찾기

describe('그룹 판정과 찾기', () => {
  const idx = indexGroups(GROUPS);
  it('9. 동적·동기화·메일·역할·수업 팀 그룹은 막는다', () => {
    ['g-dyn', 'g-sync', 'g-dl', 'g-role', 'g-class'].forEach((id) => expect(groupBlock(GROUPS.find((g) => g.id === id) as IAcctGroup)).toBeTruthy());
  });
  it('10. 보안 그룹·M365 그룹(팀 포함)은 바꿀 수 있다', () => {
    ['g-staff', 'g-1'].forEach((id) => expect(groupBlock(GROUPS.find((g) => g.id === id) as IAcctGroup)).toBeUndefined());
  });
  it('11. 이름·메일·id로 찾는다(띄어쓰기·대소문자 무시)', () => {
    expect(findGroup('교 직 원', idx).group?.id).toBe('g-staff');
    expect(findGroup('STAFF@school.kr', idx).group?.id).toBe('g-staff');
    expect(findGroup('g-1', idx).group).toBeUndefined(); // id 모양이 아니면 이름으로만
  });
  it('12. 같은 이름 그룹이 둘이면 메일로 적으라고 한다', () => {
    expect(findGroup('연구부', idx).error).toContain('research1@school.kr');
    expect(findGroup('research2@school.kr', idx).group?.id).toBe('g-dupB');
  });
  it('13. 없는 그룹은 오류', () => {
    expect(findGroup('없는부', idx).error).toContain('찾지 못했습니다');
  });
});

describe('라이선스 찾기', () => {
  it('14. 한글 이름·제품 코드·id 모두 받는다', () => {
    expect(findSku('Office 365 A1 (교직원)', SKUS).sku?.skuId).toBe('sku-a1');
    expect(findSku('office365a1(교직원)', SKUS).sku?.skuId).toBe('sku-a1');
    expect(findSku('m365edu_a3_faculty', SKUS).sku?.skuId).toBe('sku-a3');
    expect(findSku('sku-x', SKUS).sku?.skuId).toBe('sku-x');
  });
  it('15. 없는 라이선스는 학교에 있는 이름을 알려 준다', () => {
    const e = findSku('A5', SKUS).error as string;
    expect(e).toContain('Office 365 A1 (교직원)');
  });
  it('16. 직접 받은 것과 그룹으로 받은 것을 나눈다', () => {
    const u = { licenseAssignmentStates: [{ skuId: 'A', assignedByGroup: null }, { skuId: 'B', assignedByGroup: 'g' }, { skuId: 'A', assignedByGroup: 'g2' }] };
    expect(Object.keys(directLicenses(u))).toEqual(['a']);
    expect(groupLicenses(u).sort()).toEqual(['a', 'b']);
  });
  it('17. licenseAssignmentStates가 없으면 assignedLicenses를 직접으로 본다', () => {
    expect(Object.keys(directLicenses({ assignedLicenses: [{ skuId: 'X' }] }))).toEqual(['x']);
  });
  it('18. 정지된 구독은 0개, 회사 단위 구독은 뺀다', async () => {
    const l = await loadSkuList(async <T,>() => ({ value: [{ skuId: 'a', skuPartNumber: 'A', capabilityStatus: 'Suspended', prepaidUnits: { enabled: 9 } }, { skuId: 'b', skuPartNumber: 'B', appliesTo: 'Company' }] }) as unknown as T);
    expect(l).toEqual([{ skuId: 'a', skuPartNumber: 'A', consumed: 0, enabled: 0 }]);
  });
});

// ---------------------------------------------------------------- 계획

describe('그룹 계획', () => {
  it('19. 목록에 새로 적은 그룹은 넣고, 지운 그룹은 뺀다', async () => {
    const f = new Fake([user('a')], { a: ['g-staff', 'g-1'] });
    const p = await planOf(f, [row('a', '교직원, 2학년부', '')]);
    const a = p.changes[0].access!;
    expect(a.groupsAdd.map((g) => g.id)).toEqual(['g-2']);
    expect(a.groupsRemove.map((g) => g.id)).toEqual(['g-1']);
  });
  it('20. 지금과 같으면 그대로(바꿀 것 없음)', async () => {
    const f = new Fake([user('a')], { a: ['g-staff', 'g-1'] });
    const p = await planOf(f, [row('a', '1학년부, 교직원', '')]);
    expect(p.changes).toHaveLength(0);
    expect(p.same).toBe(1);
  });
  it('21. 앱이 못 바꾸는 그룹(동적·메일)은 목록에 없어도 빼지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-dyn', 'g-dl', 'g-class', 'g-1'] });
    const p = await planOf(f, [row('a', '-', '')]);
    expect(p.changes[0].access!.groupsRemove.map((g) => g.id)).toEqual(['g-1']);
  });
  it('22. 못 바꾸는 그룹을 새로 적으면 그 줄은 오류', async () => {
    const f = new Fake([user('a')]);
    const p = await planOf(f, [row('a', '자동 그룹', '')]);
    expect(errs(p).join()).toContain('동적 그룹');
    expect(p.changes).toHaveLength(0);
  });
  it('23. 이미 속한 못 바꾸는 그룹을 적어 두는 것은 괜찮다', async () => {
    const f = new Fake([user('a')], { a: ['g-dl', 'g-1'] });
    const p = await planOf(f, [row('a', '안내 메일, 1학년부', '')]);
    expect(errs(p)).toEqual([]);
    expect(p.same).toBe(1);
  });
  it('24. 역할 그룹·수업 팀을 새로 넣으려 하면 오류', async () => {
    const f = new Fake([user('a')]);
    const p = await planOf(f, [row('a', '관리자 그룹', '')]);
    expect(errs(p).join()).toContain('관리자 역할');
    const q = await planOf(f, [row('a', '1-1 국어', '')]);
    expect(errs(q).join()).toContain('수업 팀');
  });
  it('25. 없는 그룹·겹치는 이름이 하나라도 있으면 그 분은 하나도 안 바꾼다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planOf(f, [['선생a', 'a@school.kr', '연구부(바꿈)', '', '', '', '교직원, 동명', '']]);
    expect(errs(p).join()).toContain("'동명'");
    expect(p.changes).toHaveLength(0);
  });
  it('26. 그룹 칸 - 는 모두 빼기 경고', async () => {
    const f = new Fake([user('a')], { a: ['g-1', 'g-2'] });
    const p = await planOf(f, [row('a', '-', '')]);
    expect(warns(p).join()).toContain('모두 뺍니다');
  });
  it('27. Teams 팀에서 빼면 경고', async () => {
    const f = new Fake([user('a')], { a: ['g-staff'] });
    const p = await planOf(f, [row('a', '1학년부', '')]);
    expect(warns(p).join()).toContain('Teams 팀에서도 빠집니다');
  });
  it('28. 그룹을 못 읽었으면 그룹 칸만 건너뛰고(경고 한 번) 부서는 바꾼다', async () => {
    const f = new Fake([user('a'), user('b')]);
    f.fail['GET /groups?'] = { status: 403 };
    const p = await planOf(f, [['선생a', 'a@school.kr', '연구부', '', '', '', '교직원', ''], row('b', '교직원', '')]);
    expect(errs(p)).toEqual([]);
    expect(warns(p).filter((w) => w.indexOf('그룹을(를) 읽지 못해') >= 0)).toHaveLength(1);
    expect(p.changes.map((c) => c.userId)).toEqual(['a']);
    expect(p.changes[0].access).toBeUndefined();
  });
  it('29. 그룹 계획은 부서 바꾸기와 함께 한 줄로', async () => {
    const f = new Fake([user('a')]);
    const p = await planOf(f, [['선생a', 'a@school.kr', '연구부', '', '', '', '교직원', '']]);
    expect(p.changes[0].after).toEqual({ department: '연구부' });
    expect(p.changes[0].access!.groupsAdd).toHaveLength(1);
  });
});

describe('라이선스 계획', () => {
  it('30. 새로 적은 라이선스는 주고, 지운 라이선스는 뺀다(꺼 둔 기능 기록)', async () => {
    const f = new Fake([user('a')]);
    const p = await planOf(f, [row('a', '', 'POWER_BI_STANDARD')]);
    const a = p.changes[0].access!;
    expect(a.licAdd.map((l) => l.skuId)).toEqual(['sku-x']);
    expect(a.licRemove).toEqual([{ skuId: 'sku-a1', name: 'Office 365 A1 (교직원)', disabledPlans: ['p1'] }]);
    expect(warns(p).join()).toContain('30일');
  });
  it('31. 남은 개수를 앞 줄부터 쓰고 모자라면 그 줄은 오류', async () => {
    const f = new Fake([user('a', { assignedLicenses: [], licenseAssignmentStates: [] }), user('b', { assignedLicenses: [], licenseAssignmentStates: [] }), user('c', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', 'Office 365 A1 (교직원)'), row('b', '', 'Office 365 A1 (교직원)'), row('c', '', 'Office 365 A1 (교직원)')]);
    expect(p.changes).toHaveLength(2);
    expect(errs(p).join()).toContain('모자랍니다');
  });
  it('32. 앞 줄에서 뺀 라이선스는 뒤 줄이 쓸 수 있다', async () => {
    const f = new Fake([user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] }), user('b', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', '-'), row('b', '', 'M365EDU_A3_FACULTY')]);
    expect(errs(p)).toEqual([]);
    expect(p.changes).toHaveLength(2);
  });
  it('33. 그룹으로 받은 라이선스는 적어도 다시 주지 않고, 안 적어도 빼지 않는다', async () => {
    const f = new Fake([user('a', { assignedLicenses: [{ skuId: 'sku-x' }], licenseAssignmentStates: [{ skuId: 'sku-x', assignedByGroup: 'g' }] })]);
    expect((await planOf(f, [row('a', '', 'POWER_BI_STANDARD')])).same).toBe(1);
    expect((await planOf(f, [row('a', '', '-')])).same).toBe(1);
  });
  it('34. 직접+그룹으로 받은 라이선스를 빼면 계속 쓸 수 있다고 알린다', async () => {
    const f = new Fake([user('a', { licenseAssignmentStates: [{ skuId: 'sku-a1' }, { skuId: 'sku-a1', assignedByGroup: 'g' }] })]);
    const p = await planOf(f, [row('a', '', '-')]);
    expect(warns(p).join()).toContain('그룹으로도 받고 있어');
  });
  it('35. 사용 위치가 비면 KR로 정한다는 경고', async () => {
    const f = new Fake([user('a', { usageLocation: null, assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', 'POWER_BI_STANDARD')]);
    expect(p.changes[0].access!.usageLocation).toBe('KR');
    expect(warns(p).join()).toContain('KR');
  });
  it('36. 없는 라이선스 이름이면 그 줄은 오류', async () => {
    const f = new Fake([user('a')]);
    expect(errs(await planOf(f, [row('a', '', 'A5 교사용')])).join()).toContain('찾지 못했습니다');
  });
  it('37. 라이선스를 못 읽었으면(동의 전) 라이선스 칸만 건너뛰고 그룹은 바꾼다', async () => {
    const f = new Fake([user('a'), user('b')]);
    f.fail['GET /subscribedSkus'] = { status: 403 };
    const p = await planOf(f, [row('a', '', 'POWER_BI_STANDARD'), row('b', '교직원', '')]);
    expect(errs(p)).toEqual([]);
    expect(warns(p).join()).toContain('권한 동의');
    expect(p.changes.map((c) => c.userId)).toEqual(['b']);
  });
  it('38. 내 계정 라이선스 빼기는 막는다(앱에 못 들어와 되돌릴 수 없음)', async () => {
    const f = new Fake([user('me')]);
    const p = await planOf(f, [row('me', '', '-')], 'me');
    expect(errs(p).join()).toContain('내 계정');
    expect(p.changes).toHaveLength(0);
  });
  it('39. 남은 수 계산: enabled − consumed, 음수는 0', () => {
    expect(skuLeft([{ skuId: 'A', skuPartNumber: 'A', enabled: 1, consumed: 5 }])).toEqual({ a: 0 });
  });
  it('40. planAccess: 빈 칸 둘이면 아무것도 안 함', () => {
    expect(planAccess({ id: 'a' }, {}, undefined, undefined)).toEqual({ access: undefined, errors: [], warnings: [], skipped: [], freed: {}, used: {} });
  });
});

describe('미리 보기 비교·양식', () => {
  it('41. 그룹 계획이 바뀌면 samePlan이 다르다고 본다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p1 = await planOf(f, [row('a', '2학년부', '')]);
    f.members['g-2'] = ['a'];
    const p2 = await planOf(f, [row('a', '2학년부', '')]);
    expect(samePlan(p1.changes, p2.changes)).toBe(false);
  });
  it('42. 지금 값 양식에 바꿀 수 있는 그룹·직접 라이선스, 참고 칸에 나머지', async () => {
    const f = new Fake([user('a', { licenseAssignmentStates: [{ skuId: 'sku-a1' }, { skuId: 'sku-x', assignedByGroup: 'g' }] })], { a: ['g-staff', 'g-dyn', 'g-dupA'] });
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    expect(rows[0].slice(9)).toEqual(['그룹', '라이선스', '참고(앱이 바꾸지 않는 그룹·라이선스)', '처음 그룹(고치지 마세요)', '처음 라이선스(고치지 마세요)']);
    expect(rows[1][9].split(', ').sort()).toEqual(['research1@school.kr', '교직원']);
    expect(rows[1][10]).toBe('Office 365 A1 (교직원)');
    expect(rows[1][11]).toContain('자동 그룹');
    expect(rows[1][11]).toContain('POWER_BI_STANDARD');
  });
  it('43. 라이선스를 못 읽으면 지금 값 양식에서 라이선스 칸을 뺀다', async () => {
    const f = new Fake([user('a')]);
    f.fail['GET /subscribedSkus'] = { status: 403 };
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    expect(rows[0]).not.toContain('라이선스');
    expect(rows[0]).toContain('그룹');
  });
  it('44. 빈 양식에는 그룹·라이선스 칸이 있고 참고 칸은 없다', () => {
    expect(acctTemplateRows()[0]).toEqual(ACCT_HEADERS.concat(['그룹', '라이선스']));
  });
  it('45. 지금 값 양식을 그대로 올리면 바꿀 것이 없다', async () => {
    const f = new Fake([user('a'), user('b')], { a: ['g-staff', 'g-dupB'], b: ['g-1'] });
    const access = await f.access();
    const rows = acctTemplateRows(Object.values(f.users), access);
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access });
    expect(errs(p)).toEqual([]);
    expect(p.changes).toHaveLength(0);
  });
});

// ---------------------------------------------------------------- 실행·되돌리기

async function applied(f: Fake, rows: string[][], o: Partial<IAcctDeps> = {}): Promise<Awaited<ReturnType<typeof applyAcctPlan>>> {
  const p = await planOf(f, rows);
  return applyAcctPlan(f.deps(o), p.changes);
}

describe('실행', () => {
  it('46. 그룹 넣기·빼기와 라이선스가 실제로 바뀐다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const r = await applied(f, [row('a', '2학년부', 'POWER_BI_STANDARD')]);
    expect(r.ok).toBe(1);
    expect(f.groupsOf('a')).toEqual(['g-2']);
    expect(f.lic('a')).toEqual(['sku-x']);
  });
  it('47. 순서: 그룹 넣기 → 라이선스 → 그룹 빼기', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    await applied(f, [row('a', '2학년부', 'POWER_BI_STANDARD')]);
    const w = f.log.filter((l) => !l.startsWith('GET'));
    expect(w).toEqual(['POST /groups/g-2/members/$ref', 'POST /users/a/assignLicense', 'DELETE /groups/g-1/members/a/$ref']);
  });
  it('48. 이미 회원(400)·이미 빠짐(404)은 성공으로 본다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planOf(f, [row('a', '2학년부', '')]);
    f.members['g-2'] = ['a'];
    f.members['g-1'] = [];
    const r = await applyAcctPlan(f.deps(), p.changes);
    expect(r.ok).toBe(1);
  });
  it('49. 그룹 하나만 실패하면 일부만(partial), 나머지는 계속', async () => {
    const f = new Fake([user('a'), user('b')], { a: ['g-1'], b: [] });
    f.fail['POST /groups/g-2'] = { status: 403 };
    const r = await applied(f, [row('a', '2학년부', ''), row('b', '교직원', '')]);
    expect(r.partial).toBe(1);
    expect(r.ok).toBe(1);
    const a = f.history!.runs[0].items.find((i) => i.userId === 'a')!;
    expect(a.access!.groupsRemove[0].r).toBe('ok');
    expect(a.result).toBe('partial');
    expect(a.error).toContain('권한이 없습니다');
  });
  it('50. 라이선스가 모자라 실패하면 알아들을 말로', async () => {
    const f = new Fake([user('a', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', 'POWER_BI_STANDARD')]);
    f.skus.find((s) => s.skuId === 'sku-x')!.consumed = 1000;
    await applyAcctPlan(f.deps(), p.changes);
    expect(f.history!.runs[0].items[0].error).toContain('남은 라이선스가 없습니다');
    expect(f.history!.runs[0].items[0].result).toBe('fail');
  });
  it('51. 사용 위치가 비면 PATCH로 KR을 먼저 넣고 라이선스를 준다', async () => {
    const f = new Fake([user('a', { usageLocation: null, assignedLicenses: [], licenseAssignmentStates: [] })]);
    const r = await applied(f, [row('a', '', 'POWER_BI_STANDARD')]);
    expect(r.ok).toBe(1);
    expect(f.users.a.usageLocation).toBe('KR');
    expect(f.lic('a')).toEqual(['sku-x']);
  });
  it('52. 팀 소유자는 팀에서 빼지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-staff'] });
    f.owners['g-staff'] = ['a'];
    await applied(f, [row('a', '-', '')]);
    expect(f.groupsOf('a')).toEqual(['g-staff']);
    expect(f.history!.runs[0].items[0].error).toContain('소유자');
  });
  it('53. 테스트 주소는 내 계정이라도 그룹·라이선스를 바꾸지 않는다', async () => {
    const f = new Fake([user('me')], { me: ['g-1'] });
    const r = await applied(f, [row('me', '-', '-')], { test: true });
    expect(r.simulated).toBe(1);
    expect(f.groupsOf('me')).toEqual(['g-1']);
    expect(f.lic('me')).toEqual(['sku-a1']);
    expect(f.log.filter((l) => !l.startsWith('GET'))).toEqual([]);
  });
  it('54. 테스트 주소: 내 부서는 실제로, 그룹은 시험으로 → 결과 ok와 simulated가 섞여도 ok', async () => {
    const f = new Fake([user('me')]);
    await applied(f, [['선생me', 'me@school.kr', '연구부', '', '', '', '교직원', '']], { test: true });
    expect(f.users.me.department).toBe('연구부');
    expect(f.groupsOf('me')).toEqual([]);
    expect(f.history!.runs[0].items[0].result).toBe('ok');
  });
  it('55. 처음 세 분이 모두 권한 오류면 나머지는 멈춘다(그룹만 바꿀 때도)', async () => {
    const list = ['a', 'b', 'c', 'd', 'e'].map((x) => user(x));
    const f = new Fake(list);
    f.fail['POST /groups/'] = { status: 403 };
    const p = await planOf(f, list.map((u) => row(u.id, '교직원', '')));
    const r = await applyAcctPlan(f.deps(), p.changes);
    expect(r.stoppedForRights).toBe(true);
    expect(f.log.filter((l) => l.startsWith('POST /groups')).length).toBeLessThan(5);
  });
  it('56. 기록에는 결과 없는 깨끗한 계획 사본이 먼저 남는다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planOf(f, [row('a', '2학년부', '')]);
    const saved: string[] = [];
    await applyAcctPlan({ ...f.deps(), saveHistory: async (h) => { saved.push(JSON.stringify(h)); f.history = JSON.parse(JSON.stringify(h)); } }, p.changes);
    expect(saved[0]).not.toContain('"r":"ok"');
    expect(p.changes[0].access!.groupsAdd[0].r).toBeUndefined(); // 미리 보기 계획은 건드리지 않음
  });
});

describe('되돌리기', () => {
  it('57. 넣은 그룹은 빼고 뺀 그룹은 다시 넣고 라이선스는 꺼 둔 기능까지 그대로', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    await applied(f, [row('a', '2학년부', 'POWER_BI_STANDARD')]);
    const r = await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(r.ok).toBe(1);
    expect(f.groupsOf('a')).toEqual(['g-1']);
    expect(f.users.a.assignedLicenses).toEqual([{ skuId: 'sku-a1', disabledPlans: ['p1'] }]);
    expect(f.history!.runs[0].rolledBackAt).toBeTruthy();
  });
  it('58. 그사이 누가 이미 되돌려 놓았으면 건드리지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    await applied(f, [row('a', '2학년부', '')]);
    f.members['g-2'] = [];
    f.members['g-1'] = ['a'];
    const n = f.log.length;
    const r = await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.log.slice(n).filter((l) => !l.startsWith('GET'))).toEqual([]);
    expect(r.ok).toBe(0);
  });
  it('59. 실패한 항목은 되돌리지 않고, 성공한 항목만 되돌린다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    f.fail['POST /groups/g-2'] = { status: 403 };
    await applied(f, [row('a', '2학년부', '')]);
    delete f.fail['POST /groups/g-2'];
    await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.groupsOf('a')).toEqual(['g-1']);
    expect(f.log.filter((l) => l === 'DELETE /groups/g-2/members/a/$ref')).toHaveLength(0);
  });
  it('60. 되돌리기 실패가 있으면 되돌림 표시를 하지 않고, 다시 누르면 남은 것만', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    await applied(f, [row('a', '2학년부', 'POWER_BI_STANDARD')]);
    f.fail['POST /users/a/assignLicense'] = { status: 503 };
    const r1 = await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(r1.failed).toBe(1);
    expect(f.history!.runs[0].rolledBackAt).toBeUndefined();
    delete f.fail['POST /users/a/assignLicense'];
    const n = f.log.length;
    await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.log.slice(n).filter((l) => !l.startsWith('GET'))).toEqual(['POST /users/a/assignLicense']);
    expect(f.history!.runs[0].rolledBackAt).toBeTruthy();
  });
  it('61. 테스트 기록은 그룹·라이선스도 되돌린 것으로만 표시', async () => {
    const f = new Fake([user('me')], { me: ['g-1'] });
    await applied(f, [row('me', '2학년부', '')], { test: true });
    const n = f.log.length;
    const r = await rollbackAcctRun(f.deps({ test: true }), f.history!.runs[0].at);
    expect(r.simulated).toBe(1);
    expect(f.log.slice(n).filter((l) => !l.startsWith('GET'))).toEqual([]);
  });
  it('62. 끝나지 않은 기록(결과 없음)도 지금 상태를 보고 되돌린다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planOf(f, [row('a', '2학년부', '')]);
    // 넣기만 하고 창이 닫힘
    f.members['g-2'] = ['a'];
    f.history = {
      runs: [{ at: '2026-12-11T09:00:00Z', by: '관리자', byMail: 'x@school.kr', status: 'running', items: [{ userId: 'a', mail: 'a@school.kr', name: 'a', before: p.changes[0].before, after: {}, access: JSON.parse(JSON.stringify(p.changes[0].access)) }] }]
    };
    await rollbackAcctRun(f.deps(), '2026-12-11T09:00:00Z');
    expect(f.groupsOf('a')).toEqual(['g-1']);
  });
  it('63. 1.86.0 전 기록(그룹·라이선스 없음)도 예전처럼 되돌린다', async () => {
    const f = new Fake([user('a', { department: '연구부' })]);
    f.history = {
      runs: [{ at: '2026-12-10T09:00:00Z', by: '관리자', byMail: 'x@school.kr', status: 'done', items: [{ userId: 'a', mail: 'a@school.kr', name: 'a', before: { department: '교무부', jobTitle: '교사', businessPhones: '100', officeLocation: '교무실' } as never, after: { department: '연구부' }, result: 'ok' }] }]
    };
    const r = await rollbackAcctRun(f.deps(), '2026-12-10T09:00:00Z');
    expect(r.ok).toBe(1);
    expect(f.users.a.department).toBe('교무부');
  });
});

describe('오류 문구', () => {
  it('64. 상태별 문구', () => {
    expect(accessError({ status: 403 }, 'x')).toContain('권한이 없습니다');
    expect(accessError({ status: 400, message: 'License assignment failed because of invalid usage location' }, 'x')).toContain('사용 위치');
    expect(accessError({ status: 400, message: 'dependent service plan' }, 'x')).toContain('기대고');
    expect(accessError({ status: 404 }, 'x')).toContain('찾지 못했습니다');
    expect(accessError({ status: 500, message: 'boom' }, 'x')).toContain('boom');
  });
  it('65. 그룹 읽기 권한 오류는 권한 받기 안내', async () => {
    const f = new Fake([user('a')]);
    f.fail['GET /groups?'] = { status: 403 };
    const a = await f.access();
    expect(a.groupError).toContain('권한 동의');
  });
});

// ---------------------------------------------------------------- 1회차 검토 뒤 더한 시험

describe('검토 1회차 보강', () => {
  it('66. 처음 목록 칸이 있으면 양식을 받은 뒤 새로 들어간 그룹은 빼지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const access = await f.access();
    const rows = acctTemplateRows(Object.values(f.users), access);
    f.members['g-staff'] = ['a']; // 양식을 받은 뒤 교직원 팀에 들어감
    rows[1][9] = '2학년부'; // 1학년부 → 2학년부로 고침
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access: await f.access() });
    const a = p.changes[0].access!;
    expect(a.groupsRemove.map((g) => g.id)).toEqual(['g-1']);
    expect(a.groupsAdd.map((g) => g.id)).toEqual(['g-2']);
    expect(warns(p).join()).toContain("새로 들어간 그룹 '교직원'");
  });
  it('67. 처음 라이선스 칸: 양식 뒤 새로 받은 라이선스도 그대로', async () => {
    const f = new Fake([user('a')]);
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    f.users.a.assignedLicenses = [{ skuId: 'sku-a1' }, { skuId: 'sku-x' }];
    f.users.a.licenseAssignmentStates = [{ skuId: 'sku-a1' }, { skuId: 'sku-x' }];
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access: await f.access() });
    expect(p.changes).toHaveLength(0); // sku-x는 처음 목록에 없어 빼지 않음
  });
  it('68. 처음 목록 칸은 머리글로 알아본다', () => {
    expect(headerField('처음 그룹(고치지 마세요)')).toBe('groupsBase');
    expect(headerField('처음 라이선스(고치지 마세요)')).toBe('licensesBase');
  });
  it('69. 빼는 줄이 주는 줄보다 아래에 있어도 남은 수로 센다', async () => {
    const f = new Fake([user('b', { assignedLicenses: [], licenseAssignmentStates: [] }), user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] })]);
    const p = await planOf(f, [row('b', '', 'M365EDU_A3_FACULTY'), row('a', '', '-')]);
    expect(errs(p)).toEqual([]);
  });
  it('70. 그룹으로도 받는 라이선스는 빼도 남은 수가 늘지 않는다', async () => {
    const f = new Fake([
      user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }, { skuId: 'sku-a3', assignedByGroup: 'g' }] }),
      user('b', { assignedLicenses: [], licenseAssignmentStates: [] })
    ]);
    const p = await planOf(f, [row('a', '', '-'), row('b', '', 'M365EDU_A3_FACULTY')]);
    expect(errs(p).join()).toContain('모자랍니다');
  });
  it('71. 오류가 난 분이 쓰려던 라이선스는 다른 분 몫으로 남는다', async () => {
    const f = new Fake([user('a', { assignedLicenses: [], licenseAssignmentStates: [] }), user('b', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    f.skus.find((s) => s.skuId === 'sku-a1')!.consumed = 99; // 1개 남음
    const p = await planOf(f, [row('a', '없는부', 'Office 365 A1 (교직원)'), row('b', '', 'Office 365 A1 (교직원)')]);
    expect(p.changes.map((c) => c.userId)).toEqual(['b']);
  });
  it('72. 체크를 푼 분은 라이선스 수 계산에서 뺀다', async () => {
    const f = new Fake([user('a', { assignedLicenses: [], licenseAssignmentStates: [] }), user('b', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    f.skus.find((s) => s.skuId === 'sku-a1')!.consumed = 99;
    const parsed = sheetOf([row('a', '', 'Office 365 A1 (교직원)'), row('b', '', 'Office 365 A1 (교직원)')]);
    const users = Object.values(f.users);
    const access = await f.access();
    expect(errs(buildAcctPlan(parsed, users, { access }))).toHaveLength(1);
    expect(errs(buildAcctPlan(parsed, users, { access, skipIds: { a: true } }))).toEqual([]);
  });
  it('73. 실행은 라이선스를 빼는 분을 먼저 한다', async () => {
    const f = new Fake([user('b', { assignedLicenses: [], licenseAssignmentStates: [] }), user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] })]);
    const p = await planOf(f, [row('b', '', 'M365EDU_A3_FACULTY'), row('a', '', '-')]);
    f.skus.find((s) => s.skuId === 'sku-a3')!.consumed = 10;
    const orig = f.call;
    f.call = async <T,>(m: string, path: string, body?: unknown): Promise<T> => {
      if (path === '/users/a/assignLicense') f.skus.find((s) => s.skuId === 'sku-a3')!.consumed = 9;
      return orig<T>(m, path, body);
    };
    const r = await applyAcctPlan(f.deps(), p.changes);
    expect(r.ok).toBe(2);
    const order = f.log.filter((l) => l.indexOf('assignLicense') > 0);
    expect(order).toEqual(['POST /users/a/assignLicense', 'POST /users/b/assignLicense']);
  });
  it('74. 사용 위치를 못 정하면 라이선스 주기를 하지 않고 까닭을 적는다', async () => {
    const f = new Fake([user('a', { usageLocation: null, assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', 'POWER_BI_STANDARD')]);
    f.fail['PATCH /users/a'] = { status: 400, message: 'bad' };
    await applyAcctPlan(f.deps(), p.changes);
    expect(f.log.some((l) => l.indexOf('assignLicense') > 0)).toBe(false);
    expect(f.history!.runs[0].items[0].error).toContain('사용 위치');
  });
  it('75. 메일 사용 보안 그룹은 따로 알린다', () => {
    expect(groupBlock(G('m', '반 메일', { mailEnabled: true, securityEnabled: true }))).toContain('메일 사용 보안 그룹');
  });
  it('76. 쉼표가 든 그룹 이름은 양식에 메일(없으면 id)로 적어 다시 올려도 맞는다', async () => {
    const f = new Fake([user('a')], { a: ['g-comma'] });
    f.groups = f.groups.concat([G('g-comma', '1,2학년 교사', { mail: 'onetwo@school.kr' })]);
    const access = await f.access();
    const rows = acctTemplateRows(Object.values(f.users), access);
    expect(rows[1][9]).toBe('onetwo@school.kr');
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access });
    expect(errs(p)).toEqual([]);
    expect(p.changes).toHaveLength(0);
  });
  it('77. 되돌릴 때도 팀 소유자가 되었으면 빼지 않는다', async () => {
    const f = new Fake([user('a')]);
    await applied(f, [row('a', '교직원', '')]);
    f.owners['g-staff'] = ['a'];
    const r = await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.groupsOf('a')).toEqual(['g-staff']);
    expect(r.failed).toBe(1);
    expect(f.history!.runs[0].items[0].undoNote).toContain('소유자');
  });
  it('78. 팀 소유자 확인을 못 하면 빼지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-staff'] });
    f.fail['GET /groups/g-staff/owners'] = { status: 503 };
    await applied(f, [row('a', '-', '')]);
    expect(f.groupsOf('a')).toEqual(['g-staff']);
    expect(f.history!.runs[0].items[0].error).toContain('확인하지 못해');
  });
  it('79. 라이선스를 주는 그룹에서 빼면 경고하고 확인 대상(lic)으로 표시', async () => {
    const f = new Fake([user('a')], { a: ['g-lic'] });
    f.groups = f.groups.concat([G('g-lic', 'A3 교사', { assignedLicenses: [{ skuId: 'sku-a3' }] })]);
    const p = await planOf(f, [row('a', '-', '')]);
    expect(p.changes[0].access!.groupsRemove[0].lic).toBe(true);
    expect(warns(p).join()).toContain('라이선스를 주는 그룹');
  });
  it('80. 라이선스 상태를 못 읽은 계정은 라이선스를 바꾸지 않는다', async () => {
    const f = new Fake([user('a', { licenseAssignmentStates: undefined })]);
    const p = await planOf(f, [row('a', '', '-')]);
    expect(errs(p).join()).toContain('라이선스 상태');
  });
  it('81. 그룹을 읽지 못한 계정(memberOf 없음)은 오류', () => {
    const p = planAccess({ id: 'z' }, { groups: ['교직원'] }, { groups: GROUPS, memberOf: {}, skus: SKUS }, indexGroups(GROUPS));
    expect(p.errors.join()).toContain('속한 그룹을 읽지 못했습니다');
  });
  it('82. 되돌리면 사용 위치는 그대로 둔다고 적는다', async () => {
    const f = new Fake([user('a', { usageLocation: null, assignedLicenses: [], licenseAssignmentStates: [] })]);
    await applied(f, [row('a', '', 'POWER_BI_STANDARD')]);
    await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.history!.runs[0].items[0].undoNote).toContain('사용 위치');
    expect(f.lic('a')).toEqual([]);
  });
});

describe('검토 2회차 보강', () => {
  const noBase = async (f: Fake, rows: string[][], meId?: string): Promise<ReturnType<typeof buildAcctPlan>> =>
    buildAcctPlan(parseAcctSheets([{ name: 's', rows: [HEAD_NOBASE].concat(rows) }]), Object.values(f.users), { access: await f.access(), meId });
  it('83. 처음 칸이 없는 엑셀(빈 양식)은 넣기만 하고 빼지 않는다', async () => {
    const f = new Fake([user('a')], { a: ['g-1', 'g-staff'] });
    const p = await noBase(f, [row('a', '2학년부', 'POWER_BI_STANDARD')]);
    const a = p.changes[0].access!;
    expect(a.groupsAdd.map((g) => g.id)).toEqual(['g-2']);
    expect(a.groupsRemove).toEqual([]);
    expect(a.licAdd.map((l) => l.skuId)).toEqual(['sku-x']);
    expect(a.licRemove).toEqual([]);
  });
  it("84. 처음 칸이 없으면 '-'(모두 빼기)는 오류", async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await noBase(f, [row('a', '-', '-')]);
    expect(errs(p).join()).toContain('지금 값을 채운 양식');
    expect(p.changes).toHaveLength(0);
  });
  it('85. 양식을 받은 뒤 빠진 그룹은 다시 넣지 않는다(경고는 보임)', async () => {
    const f = new Fake([user('a')], { a: ['g-1', 'g-2'] });
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    f.members['g-2'] = []; // 그사이 누가 뺌
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access: await f.access() });
    expect(p.changes).toHaveLength(0);
    expect(warns(p).join()).toContain("빠진 그룹 '2학년부'");
  });
  it('86. 양식을 받은 뒤 회수된 라이선스는 다시 주지 않는다', async () => {
    const f = new Fake([user('a')]);
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    f.users.a.assignedLicenses = [];
    f.users.a.licenseAssignmentStates = [];
    const p = buildAcctPlan(parseAcctSheets([{ name: 's', rows }]), Object.values(f.users), { access: await f.access() });
    expect(p.changes).toHaveLength(0);
    expect(warns(p).join()).toContain('다시 주지 않습니다');
  });
  it('87. 내 계정 그룹 빼기는 막는다', async () => {
    const f = new Fake([user('me')], { me: ['g-1'] });
    const p = await planOf(f, [row('me', '-', '')], 'me');
    expect(errs(p).join()).toContain('내 계정은 여기서 그룹을 뺄 수 없습니다');
  });
  it('88. 내 계정에 그룹 넣기는 된다', async () => {
    const f = new Fake([user('me')]);
    const p = await planOf(f, [row('me', '교직원', '')], 'me');
    expect(errs(p)).toEqual([]);
    expect(p.changes).toHaveLength(1);
  });
  it("89. 처음 칸의 이름을 못 찾으면 알린다", async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planOf(f, [row('a', '1학년부, 2학년부', '').concat(['1학년부, 없어진부', ''])]);
    expect(warns(p).join()).toContain("'없어진부'을(를) 찾지 못했습니다");
  });
  it('90. 바꿔 끼우는 분은 빼기만 하는 분 다음에 실행한다', async () => {
    const f = new Fake([
      user('c', { assignedLicenses: [{ skuId: 'sku-a1' }], licenseAssignmentStates: [{ skuId: 'sku-a1' }] }),
      user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] })
    ]);
    const p = await planOf(f, [row('c', '', 'M365EDU_A3_FACULTY'), row('a', '', '-')]);
    await applyAcctPlan(f.deps(), p.changes);
    expect(f.log.filter((l) => l.indexOf('assignLicense') > 0)).toEqual(['POST /users/a/assignLicense', 'POST /users/c/assignLicense']);
  });
  it('91. 되돌리기는 준 라이선스를 거두는 분을 먼저 한다', async () => {
    const f = new Fake([user('b', { assignedLicenses: [], licenseAssignmentStates: [] }), user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] })]);
    await applied(f, [row('a', '', '-'), row('b', '', 'M365EDU_A3_FACULTY')]);
    const n = f.log.length;
    await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.log.slice(n).filter((l) => l.indexOf('assignLicense') > 0)).toEqual(['POST /users/b/assignLicense', 'POST /users/a/assignLicense']);
    expect(f.lic('a')).toEqual(['sku-a3']);
    expect(f.lic('b')).toEqual([]);
  });
  it('92. 부서는 건너뛰고 그룹만 되돌렸으면 다시 되돌릴 수 있게 남긴다', async () => {
    const f = new Fake([user('a')]);
    await applied(f, [['선생a', 'a@school.kr', '연구부', '', '', '', '교직원', '', '', '']]);
    f.users.a.department = '교육정보부'; // 그사이 누가 바꿈
    await rollbackAcctRun(f.deps(), f.history!.runs[0].at);
    expect(f.history!.runs[0].items[0].undo).toBe('skipped');
    expect(f.history!.runs[0].rolledBackAt).toBeUndefined();
    expect(f.groupsOf('a')).toEqual([]);
  });
  it('93. 오류 줄이 빼는 라이선스는 남은 수에 더하지 않는다', async () => {
    const f = new Fake([
      user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] }),
      user('b', { assignedLicenses: [], licenseAssignmentStates: [] })
    ]);
    const p = await planOf(f, [row('a', '없는부', '-'), row('b', '', 'M365EDU_A3_FACULTY')]);
    expect(errs(p).join()).toContain('모자랍니다');
  });
  it('94. 같은 계정이 두 줄이면 빼는 수를 더하지 않는다', async () => {
    const f = new Fake([user('a', { assignedLicenses: [{ skuId: 'sku-a3' }], licenseAssignmentStates: [{ skuId: 'sku-a3' }] }), user('b', { assignedLicenses: [], licenseAssignmentStates: [] })]);
    const p = await planOf(f, [row('a', '', '-'), row('a', '', '-'), row('b', '', 'M365EDU_A3_FACULTY')]);
    expect(errs(p).join()).toContain('모자랍니다');
  });
  it('95. 기록 사본에도 라이선스 그룹 표시(lic)가 남는다', async () => {
    const f = new Fake([user('a')], { a: ['g-lic'] });
    f.groups = f.groups.concat([G('g-lic', 'A3 교사', { assignedLicenses: [{ skuId: 'sku-a3' }] })]);
    await applied(f, [row('a', '-', '')]);
    expect(f.history!.runs[0].items[0].access!.groupsRemove[0].lic).toBe(true);
  });
});

describe('1.92.0 메일 그룹 자동 실행기(허용한 메일 그룹)', () => {
  const okDl = (g: IAcctGroup): boolean => g.mail === 'dl@school.kr';
  async function planMail(f: Fake, rows: string[][]): Promise<ReturnType<typeof buildAcctPlan>> {
    const access = await f.access();
    const idx = indexGroups(access.groups);
    const filled = rows.map((r) => {
      if (r.length !== 8) return r;
      const u = f.users[r[1].split('@')[0]];
      const c = u ? accessCells(u, access, idx, okDl) : { groups: '', licenses: '' };
      return r.concat([c.groups, c.licenses]);
    });
    return buildAcctPlan(sheetOf(filled), Object.keys(f.users).map((k) => f.users[k]), { access, mailOk: okDl });
  }
  it('허용한 메일 그룹을 새로 적으면 오류가 아니라 실행기로 넣기', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planMail(f, [row('a', '1학년부, dl@school.kr', '')]);
    expect(errs(p)).toEqual([]);
    const a = p.changes[0].access!;
    expect(a.groupsAdd).toEqual([]);
    expect((a.mailAdd || []).map((g) => g.mail)).toEqual(['dl@school.kr']);
  });
  it('목록에서 지우면 실행기로 빼기(앱이 Graph로 빼지 않음)', async () => {
    const f = new Fake([user('a')], { a: ['g-1', 'g-dl'] });
    const p = await planMail(f, [row('a', '1학년부', '')]);
    const a = p.changes[0].access!;
    expect(a.groupsRemove).toEqual([]);
    expect((a.mailRemove || []).map((g) => g.mail)).toEqual(['dl@school.kr']);
  });
  it('허용하지 않은 메일 그룹은 지금처럼 오류(앱이 못 바꿈)', async () => {
    const f = new Fake([user('a')], {});
    const p = await planOf(f, [row('a', '안내 메일', '')]);
    expect(errs(p).length).toBeGreaterThan(0);
    expect(p.changes).toHaveLength(0);
  });
  it('여러 그룹을 쉼표로 한 번에: 일반 그룹은 앱이, 메일 그룹은 실행기가', async () => {
    const f = new Fake([user('a')], {});
    const p = await planMail(f, [row('a', '1학년부, 2학년부, dl@school.kr', '')]);
    const a = p.changes[0].access!;
    expect(a.groupsAdd.map((g) => g.id).sort()).toEqual(['g-1', 'g-2']);
    expect((a.mailAdd || []).length).toBe(1);
  });
  it('메일 그룹만 바뀌는 분은 실제 주소에서 바꾼 것으로 기록(테스트로 잘못 기록되지 않음), Graph로는 아무것도 안 함', async () => {
    const f = new Fake([user('a')], { a: ['g-1'] });
    const p = await planMail(f, [row('a', '1학년부, dl@school.kr', '')]);
    const r = await applyAcctPlan(f.deps(), p.changes);
    expect(r.run.items[0].result).toBe('ok');
    expect(r.simulated).toBe(0);
    expect(f.members['g-dl'] || []).not.toContain('a');
  });
  it('지금 값 양식: 허용한 메일 그룹은 그룹 칸에(참고 칸 아님)', async () => {
    const f = new Fake([user('a')], { a: ['g-dl'] });
    const rows = acctTemplateRows(Object.values(f.users), await f.access(), okDl);
    expect(rows[1][9]).toContain('안내 메일');
    expect(rows[1][11] || '').not.toContain('안내 메일');
  });
});

describe('1.93.0 성·이름(성 빼고)·표시 이름 칸', () => {
  const H = ['이름', '메일', '성', '이름(성 빼고)', '표시 이름'];
  const parse = (rows: string[][]): ReturnType<typeof parseAcctSheets> => parseAcctSheets([{ name: '선생님 계정 정보', rows: [H].concat(rows) }]);
  it('머리글을 알아보고 바뀐 칸만 바꾼다', async () => {
    const f = new Fake([user('a', { surname: '선', givenName: '생a' } as never)]);
    const p = buildAcctPlan(parse([['선생a', 'a@school.kr', '김', '생a', '김선생']]), Object.values(f.users), { access: await f.access() });
    expect(errs(p)).toEqual([]);
    expect(p.changes[0].after).toEqual({ surname: '김', displayName: '김선생' });
    expect(warns(p).join()).toContain('표시 이름');
  });
  it('표시 이름은 - 나 빈 칸 지우기로도 지우지 않는다', async () => {
    const f = new Fake([user('a')]);
    const p = buildAcctPlan(parse([['선생a', 'a@school.kr', '', '', '-']]), Object.values(f.users), { access: await f.access(), blankClears: true });
    expect(p.changes.every((c) => !('displayName' in c.after))).toBe(true);
  });
  it('지금 값 양식에 성·이름·표시 이름이 들어간다', async () => {
    const f = new Fake([user('a', { surname: '선', givenName: '생a' } as never)]);
    const rows = acctTemplateRows(Object.values(f.users), await f.access());
    expect(rows[0].slice(1, 4)).toEqual(['성', '이름(성 빼고)', '표시 이름']);
    expect(rows[1].slice(1, 4)).toEqual(['선', '생a', '선생a']);
  });
});
