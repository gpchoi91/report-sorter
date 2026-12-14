import { studentPrefix, studentPrefixNote } from './enrollAccounts';
import { gradCandidates } from './graduates';
import { IAccessChange, assignLicenses, runAccess, undoAccess } from './m365Ops';
import { opsErrors, runnerTamper, unfinishedRuns } from './exoRunnerStore';
import { IMailOp, IMailRunRec, RUNNER_MAX_PER_JOB } from './exoRunner';
import { ICUser } from './m365Center';

// 2회차 g5: 학적변동·M365 계정 관리 보완(시험용 주소만, 실제 이름 없음)

const stu = (upn: string, extra: Partial<ICUser> = {}): ICUser => ({ id: upn, displayName: `학생 ${upn}`, userPrincipalName: upn, accountEnabled: true, ...extra } as ICUser);

describe('E-28·E-29·E-44 학생 계정 앞자리', () => {
  it('올해 학년도 앞자리 계정이 있으면 소수여도 그것을 쓴다(다수결은 알림만)', () => {
    const users = [stu('25_10101@s.kr'), stu('25_10102@s.kr'), stu('25_20101@s.kr'), stu('26_10101@s.kr')];
    expect(studentPrefix(users, 2026)).toBe('26');
    expect(studentPrefixNote(users, 2026)).toContain("'25_'");
    expect(studentPrefixNote(users.slice(3), 2026)).toBeUndefined();
  });
  it('올해 앞자리 계정이 없으면 다수결, 앞자리를 안 쓰는 학교는 그대로', () => {
    expect(studentPrefix([stu('25_10101@s.kr'), stu('25_10102@s.kr')], 2026)).toBe('25');
    expect(studentPrefix([stu('10101@s.kr'), stu('10102@s.kr'), stu('26_10101@s.kr')], 2026)).toBe('');
    expect(studentPrefix([], 2026)).toBe('26');
  });
  it("앞자리가 '00'이면 이전 앞자리를 만들지 않는다", () => {
    const r = gradCandidates([stu('00_10101@s.kr'), stu('99_30101@s.kr')], 2100, [], { v: 1, batches: [] });
    expect(r.prefix).toBe('00');
    expect(r.list.every((x) => !x.likely)).toBe(true);
  });
});

describe('E-25·E-26 라이선스 바꾸기', () => {
  const deps = (bad: string[]): { call: (m: string, p: string, b?: unknown) => Promise<unknown>; scopes: string[]; test: boolean; bodies: unknown[] } => {
    const bodies: unknown[] = [];
    return {
      bodies,
      scopes: [],
      test: false,
      call: async (m: string, p: string, b?: unknown) => {
        bodies.push(b);
        const body = b as { addLicenses?: { skuId: string }[]; removeLicenses?: string[] };
        const ids = [...(body.addLicenses || []).map((x) => x.skuId), ...(body.removeLicenses || [])];
        if (ids.some((x) => bad.indexOf(x) >= 0)) throw Object.assign(new Error('Subscription has no available licenses (CountViolation)'), { status: 400 });
        return {};
      }
    };
  };
  it('한 번에 실패하면 SKU별로 나눠 다시 하고, 막힌 것만 실패로 적는다', async () => {
    const d = deps(['bad']);
    const a: IAccessChange = { groupsAdd: [], groupsRemove: [], licAdd: [{ skuId: 'good', name: '좋은' }, { skuId: 'bad', name: '남은 수 없음' }], licRemove: [{ skuId: 'old', name: '예전' }] };
    const out = await runAccess(d as never, 'u1', a);
    expect(a.licAdd.map((l) => l.r)).toEqual(['ok', 'fail']);
    expect(a.licAdd[1].err).toContain('남은 라이선스');
    expect(a.licRemove[0].r).toBe('ok');
    expect(out.failed).toBe(true);
    expect(out.any).toBe(true);
    // 한 번에 1번 + 나눠서 3번(넣기 먼저)
    expect(d.bodies).toHaveLength(4);
    expect((d.bodies[1] as { addLicenses: { skuId: string }[] }).addLicenses[0].skuId).toBe('good');
  });
  it('권한 오류는 나눠도 같으므로 다시 하지 않는다', async () => {
    const d = { scopes: [], test: false, n: 0, call: async () => { d.n++; throw Object.assign(new Error('forbidden'), { status: 403 }); } };
    const bad = await assignLicenses(d as never, 'u1', [{ skuId: 'a' }, { skuId: 'b' }], []);
    expect(Object.keys(bad)).toEqual(['a', 'b']);
    expect(d.n).toBe(1);
  });
  it('되돌리기는 사용 위치(국가)를 그대로 둔다고 알린다', async () => {
    const d = deps([]);
    const a: IAccessChange = { groupsAdd: [], groupsRemove: [], licAdd: [{ skuId: 'good', name: '좋은', r: 'ok' }], licRemove: [], usageLocation: 'KR' };
    const out = await undoAccess(d as never, 'u1', a, { groups: [], user: { assignedLicenses: [{ skuId: 'good' }], licenseAssignmentStates: [] } as never }, false);
    expect(a.licAdd[0].u).toBe('ok');
    expect(out.notes.join()).toContain('사용 위치');
  });
});

describe('E-16·E-17·E-18·E-19 메일 그룹 실행기 기록', () => {
  const op = (i: number, o: IMailOp['op'] = 'drop'): IMailOp => ({ g: `g${i}@s.kr`, m: '', op: o, x: `x${i}`, name: `그룹${i}` });
  it('그룹 지우기(drop)가 한도를 넘으면 막는다', () => {
    const ops = Array.from({ length: RUNNER_MAX_PER_JOB + 1 }, (_, i) => op(i));
    expect(opsErrors(ops).join()).toContain(`${RUNNER_MAX_PER_JOB}건까지`);
  });
  it('시작하지 않은 묶음이 남은 실행만 끝나지 않은 것으로 본다(막 시작한 것은 뺌)', () => {
    const rec = (at: string, jobs: number, extra: Partial<IMailRunRec> = {}): IMailRunRec =>
      ({ id: at, at, by: '관리자', email: 'a@s.kr', source: 's', title: 't', ops: [op(1, 'add'), op(2, 'add')], chunks: [[0], [1]], jobs: Array.from({ length: jobs }, (_, i) => `j${i}`), status: 'running', ...extra } as IMailRunRec);
    const now = Date.parse('2026-12-14T01:00:00Z');
    const log = { v: 1 as const, runs: [rec('2026-12-14T00:00:00Z', 1), rec('2026-12-14T00:58:00Z', 1), rec('2026-12-14T00:10:00Z', 2), rec('2026-12-14T00:20:00Z', 1, { simulated: true })] };
    expect(unfinishedRuns(log, now).map((r) => r.at)).toEqual(['2026-12-14T00:00:00Z']);
  });
  it('기록 파일을 고친 분의 메일이 없으면 믿지 않는다', () => {
    expect(runnerTamper({ lastModifiedBy: { application: { displayName: '앱' } } } as never, ['a@s.kr'], '기록')).toBeTruthy();
    expect(runnerTamper({ lastModifiedBy: { user: { email: 'A@s.kr' } } } as never, ['a@s.kr'], '기록')).toBeUndefined();
  });
});
