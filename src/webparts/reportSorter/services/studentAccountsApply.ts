import { IDirStudent, ISaGroup, ISaPlan, ISaSku, ISaStudent, classOfGroupName, isStudentUpn, renameOrder, sortSkus } from './studentAccounts';

/**
 * 학생 계정(M365) 실제 바꾸기·되돌리기.
 * 흐름: 다른 관리자 진행 중(30분) 확인 → 기록을 'running'으로 먼저 저장(바꾸기 전 값) → 주소 바꾸기 → 새 계정 만들기·라이선스 → 그룹 빼기·넣기
 *       → 다시 읽어 확인 → done/failed 저장. 중간에 끊겨도 미리 보기를 다시 만들면 끝난 것은 '그대로'로 보여 이어서 할 수 있다.
 * 테스트 주소에서는 아무것도 바꾸지 않고 '시험(바꾸지 않음)'으로만 기록한다.
 */

export const SA_SCOPES = [
  'https://graph.microsoft.com/User.ReadWrite.All',
  'https://graph.microsoft.com/GroupMember.ReadWrite.All',
  'https://graph.microsoft.com/LicenseAssignment.ReadWrite.All',
  'https://graph.microsoft.com/User-PasswordProfile.ReadWrite.All'
];
export const SA_HISTORY_FILE = '학생 계정 바꾸기 기록.json';
export const SA_LOCK_MS = 30 * 60 * 1000;
export const SA_KEEP_RUNS = 10;

export type SaCall = <T>(method: string, path: string, body?: unknown) => Promise<T>;

export type SaItemKind = 'rename' | 'create' | 'groupAdd' | 'groupRemove' | 'mail';
export interface ISaItem {
  kind: SaItemKind;
  /** 학번(학생 작업) 또는 그룹 이름 */
  label: string;
  userId?: string;
  groupId?: string;
  /** 바꾸기 전 값 */
  before?: { upn?: string; mail?: string; displayName?: string };
  /** 바꾼 값 */
  after?: { upn?: string; mail?: string; displayName?: string };
  status: 'todo' | 'done' | 'failed' | 'simulated' | 'skipped' | 'rolledBack' | 'rollbackFailed';
  error?: string;
  /** 다시 읽어 확인한 결과(옛 주소 별칭 등) */
  note?: string;
}

export interface ISaRun {
  at: string;
  by: string;
  byName?: string;
  year: number;
  /** 한 명만 먼저 해 보기 */
  trial?: boolean;
  test?: boolean;
  resetPassword: boolean;
  skuId?: string;
  status: 'running' | 'done' | 'failed';
  finishedAt?: string;
  items: ISaItem[];
  rolledBackAt?: string;
}

export interface ISaHistory {
  runs: ISaRun[];
}

export interface ISaDeps {
  call: SaCall;
  loadHistory: () => Promise<ISaHistory | undefined>;
  saveHistory: (h: ISaHistory) => Promise<void>;
  me: { mail: string; name?: string };
  test: boolean;
  now?: () => number;
  onProgress?: (done: number, total: number, text: string) => void;
  /** 새 계정이 디렉터리에 퍼질 때까지 기다리는 시간(테스트에서 0) */
  waitMs?: number[];
}

export interface ISaOptions {
  /** 학교 대표 비밀번호(저장하지 않음). 없으면 새 계정을 만들 수 없음 */
  password?: string;
  /** 재학생(주소 바꾸는 학생) 비밀번호도 대표 비밀번호로 초기화 */
  resetPassword: boolean;
  skuId?: string;
  usageLocation?: string;
}

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const errText = (e: unknown): string => {
  const x = e as { status?: number; message?: string };
  return `${x && x.status ? `${x.status} ` : ''}${(x && x.message) || String(e)}`.slice(0, 300);
};
const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

/** 다른 관리자가 30분 안에 시작해 아직 끝나지 않은 실행 */
export function othersRunning(h: ISaHistory | undefined, me: string, now: number): ISaRun | undefined {
  return (h ? h.runs : []).find((r) => r.status === 'running' && lower(r.by) !== lower(me) && now - Date.parse(r.at) < SA_LOCK_MS);
}

export function pushRun(h: ISaHistory | undefined, run: ISaRun): ISaHistory {
  const runs = [run].concat((h ? h.runs : []).filter((r) => r.at !== run.at));
  return { runs: runs.slice(0, SA_KEEP_RUNS) };
}

/** 실행 전에 만들 항목 목록(바꾸기 전 값 포함) */
export function itemsOf(plan: ISaPlan, opts: ISaOptions): ISaItem[] {
  const items: ISaItem[] = [];
  renameOrder(plan.students).order.forEach((s) =>
    items.push({
      kind: 'rename',
      label: `${s.id} ${s.name}`,
      userId: s.userId,
      before: { upn: s.fromUpn, displayName: s.fromDisplay },
      after: { upn: s.toUpn, mail: s.toUpn, displayName: s.toDisplay },
      status: 'todo'
    })
  );
  plan.students
    .filter((s) => s.action === 'create')
    .forEach((s) => items.push({ kind: 'create', label: `${s.id} ${s.name}`, after: { upn: s.toUpn, displayName: s.toDisplay }, status: opts.password ? 'todo' : 'skipped', error: opts.password ? undefined : '대표 비밀번호가 없어 만들지 않음' }));
  plan.groups.forEach((g) => {
    g.remove.forEach((m) => items.push({ kind: 'groupRemove', label: g.groupName, groupId: g.groupId, userId: m.userId, before: { upn: m.upn, displayName: m.name }, status: 'todo' }));
    g.add.forEach((m) => items.push({ kind: 'groupAdd', label: g.groupName, groupId: g.groupId, userId: m.userId, after: { upn: m.upn, displayName: m.name }, status: 'todo' }));
  });
  return items;
}

async function pool<T>(list: T[], n: number, fn: (x: T) => Promise<void>): Promise<void> {
  let i = 0;
  const run = async (): Promise<void> => {
    while (i < list.length) {
      const x = list[i++];
      await fn(x);
    }
  };
  await Promise.all(Array.from({ length: Math.min(n, list.length) }, run));
}

export class SaBusyError extends Error {
  constructor(public run: ISaRun) {
    super(`${run.byName || run.by} 선생님이 ${new Date(run.at).toTimeString().slice(0, 5)}에 시작한 학생 계정 바꾸기가 아직 진행 중일 수 있습니다. 30분이 지나도 그대로면 다시 할 수 있습니다.`);
    Object.setPrototypeOf(this, SaBusyError.prototype);
  }
}

/** 새 계정 만들기 본문 */
export function createBody(s: Pick<ISaStudent, 'toUpn' | 'toDisplay' | 'grade' | 'cls'>, password: string, usageLocation: string): Record<string, unknown> {
  return {
    accountEnabled: true,
    displayName: s.toDisplay,
    mailNickname: s.toUpn.split('@')[0],
    userPrincipalName: s.toUpn,
    usageLocation,
    jobTitle: '학생',
    department: `${s.grade}학년 ${s.cls}반`,
    passwordProfile: { password, forceChangePasswordNextSignIn: true }
  };
}

export async function applySaPlan(deps: ISaDeps, plan: ISaPlan, opts: ISaOptions, trial?: boolean): Promise<ISaRun> {
  const now = deps.now || Date.now;
  const before = await deps.loadHistory();
  const busy = othersRunning(before, deps.me.mail, now());
  if (busy) throw new SaBusyError(busy);
  if ((opts.resetPassword || plan.students.some((s) => s.action === 'create')) && !opts.password) throw new Error('새 계정을 만들거나 비밀번호를 초기화하려면 학교 대표 비밀번호를 입력해 주세요.');
  const items = itemsOf(plan, opts);
  const run: ISaRun = {
    at: new Date(now()).toISOString(),
    by: deps.me.mail,
    byName: deps.me.name,
    year: plan.year,
    trial,
    test: deps.test || undefined,
    resetPassword: opts.resetPassword,
    skuId: opts.skuId,
    status: 'running',
    items
  };
  // 바꾸기 전 값을 먼저 저장(실패하면 아무것도 바꾸지 않는다)
  let hist = pushRun(before, run);
  await deps.saveHistory(hist);
  const total = items.filter((x) => x.status === 'todo').length;
  let done = 0;
  const tick = (text: string): void => {
    done++;
    if (deps.onProgress) deps.onProgress(done, total, text);
  };
  let lastSave = now();
  const autosave = async (): Promise<void> => {
    if (now() - lastSave < 20000) return;
    lastSave = now();
    try {
      hist = pushRun(hist, run);
      await deps.saveHistory(hist);
    } catch {
      /* 다음에 다시 */
    }
  };
  const studentByUpn: { [u: string]: ISaStudent } = {};
  plan.students.forEach((s) => (studentByUpn[s.toUpn] = s));
  /** 만든 계정 주소 → id(그룹 넣기에 씀) */
  const createdId: { [u: string]: string } = {};
  const failedUser: { [u: string]: boolean } = {};

  // 1) 주소 바꾸기(순서대로: 새 주소를 지금 쓰는 계정이 먼저 비킨다)
  for (const it of items.filter((x) => x.kind === 'rename')) {
    const to = it.after as { upn: string; displayName?: string };
    if (deps.test) {
      Object.assign(it, { status: 'simulated' });
      tick(it.label);
      continue;
    }
    try {
      const body: Record<string, unknown> = { userPrincipalName: to.upn };
      if (to.displayName && it.before && to.displayName !== it.before.displayName) body.displayName = to.displayName;
      if (opts.resetPassword && opts.password) body.passwordProfile = { password: opts.password, forceChangePasswordNextSignIn: true };
      await deps.call('PATCH', `/users/${it.userId}`, body);
      Object.assign(it, { status: 'done' });
      // 기본 메일 주소도 새 주소로(옛 주소는 별칭으로 남음). 안 되면 주소만 바뀐 것으로 알린다
      try {
        await deps.call('PATCH', `/users/${it.userId}`, { mail: to.upn });
      } catch (e) {
        Object.assign(it, { note: `계정 주소는 바뀌었지만 메일 주소는 바꾸지 못했습니다(옛 주소로 계속 받음): ${errText(e)}` });
      }
    } catch (e) {
      Object.assign(it, { status: 'failed' });
      Object.assign(it, { error: errText(e) });
      failedUser[lower(to.upn)] = true;
    }
    tick(it.label);
    await autosave();
  }

  // 2) 새 계정 만들기 + 라이선스
  await pool(
    items.filter((x) => x.kind === 'create' && x.status === 'todo'),
    3,
    async (it) => {
      const s = studentByUpn[lower((it.after as { upn: string }).upn)];
      if (deps.test) {
        Object.assign(it, { status: 'simulated' });
        tick(it.label);
        return;
      }
      try {
        const u = await deps.call<{ id: string }>('POST', '/users', createBody(s, opts.password as string, opts.usageLocation || 'KR'));
        Object.assign(it, { userId: u.id });
        createdId[s.toUpn] = u.id;
        Object.assign(it, { status: 'done' });
      } catch (e) {
        // 응답만 끊겼고 실제로는 만들어졌을 수 있다: 주소로 다시 찾아 본다
        try {
          const u = await deps.call<{ id: string }>('GET', `/users/${encodeURIComponent(s.toUpn)}?$select=id`);
          Object.assign(it, { userId: u.id });
          createdId[s.toUpn] = u.id;
          Object.assign(it, { status: 'done' });
          Object.assign(it, { note: '만들기 응답은 실패했지만 계정이 만들어져 있어 이어서 진행했습니다.' });
        } catch {
          Object.assign(it, { status: 'failed' });
          Object.assign(it, { error: errText(e) });
          failedUser[s.toUpn] = true;
        }
      }
      if (it.status === 'done' && opts.skuId) {
        const waits = deps.waitMs || [2000, 5000, 10000];
        for (let k = 0; ; k++) {
          try {
            await deps.call('POST', `/users/${it.userId}/assignLicense`, { addLicenses: [{ skuId: opts.skuId, disabledPlans: [] }], removeLicenses: [] });
            break;
          } catch (e) {
            const st = (e as { status?: number }).status;
            if ((st === 404 || st === 400) && k < waits.length) {
              await sleep(waits[k]);
              continue;
            }
            Object.assign(it, { note: `계정은 만들었지만 라이선스를 넣지 못했습니다: ${errText(e)}` });
            break;
          }
        }
      }
      tick(it.label);
      await autosave();
    }
  );

  // 3) 그룹: 빼기 먼저, 넣기 나중
  const groupItems = items.filter((x) => (x.kind === 'groupRemove' || x.kind === 'groupAdd') && x.status === 'todo');
  await pool(
    groupItems.filter((x) => x.kind === 'groupRemove'),
    4,
    async (it) => {
      if (deps.test) {
        Object.assign(it, { status: 'simulated' });
      } else {
        try {
          await deps.call('DELETE', `/groups/${it.groupId}/members/${it.userId}/$ref`);
          Object.assign(it, { status: 'done' });
        } catch (e) {
          if ((e as { status?: number }).status === 404) {
            Object.assign(it, { status: 'done' });
            Object.assign(it, { note: '이미 빠져 있었음' });
          } else {
            Object.assign(it, { status: 'failed' });
            Object.assign(it, { error: errText(e) });
          }
        }
      }
      tick(it.label);
      await autosave();
    }
  );
  await pool(
    groupItems.filter((x) => x.kind === 'groupAdd'),
    4,
    async (it) => {
      const upn = lower(it.after && it.after.upn);
      if (!it.userId) it.userId = createdId[upn];
      if (deps.test) {
        Object.assign(it, { status: 'simulated' });
      } else if (!it.userId || failedUser[upn]) {
        Object.assign(it, { status: 'skipped' });
        Object.assign(it, { error: '계정 만들기·바꾸기가 실패해 넣지 않음' });
      } else {
        try {
          await deps.call('POST', `/groups/${it.groupId}/members/$ref`, { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${it.userId}` });
          Object.assign(it, { status: 'done' });
        } catch (e) {
          const msg = errText(e);
          if (/already exist/i.test(msg)) {
            Object.assign(it, { status: 'done' });
            Object.assign(it, { note: '이미 들어 있었음' });
          } else {
            Object.assign(it, { status: 'failed' });
            Object.assign(it, { error: msg });
          }
        }
      }
      tick(it.label);
      await autosave();
    }
  );

  // 4) 다시 읽어 확인(주소 바꾼 계정): 새 주소인지, 옛 주소가 별칭으로 남았는지
  if (!deps.test) {
    await pool(
      items.filter((x) => x.kind === 'rename' && x.status === 'done'),
      4,
      async (it) => {
        try {
          const u = await deps.call<{ userPrincipalName: string; mail?: string; proxyAddresses?: string[] }>('GET', `/users/${it.userId}?$select=userPrincipalName,mail,proxyAddresses`);
          if (u.userPrincipalName && lower(u.userPrincipalName) !== lower(it.after && it.after.upn)) {
            Object.assign(it, { status: 'failed' });
            Object.assign(it, { error: `다시 확인해 보니 주소가 ${u.userPrincipalName}입니다.` });
            return;
          }
          const old = lower(it.before && it.before.upn);
          const alias = (u.proxyAddresses || []).some((p) => lower(p).replace(/^smtp:/, '') === old);
          const extra = alias ? '옛 주소가 별칭으로 남아 있음' : '옛 주소 별칭은 아직 보이지 않음(메일 반영에 몇 분~몇 시간 걸릴 수 있음)';
          Object.assign(it, { note: it.note ? `${it.note} · ${extra}` : extra });
        } catch {
          /* 확인 실패는 결과에 영향 없음 */
        }
      }
    );
  }

  Object.assign(run, { status: items.some((x) => x.status === 'failed') ? 'failed' : 'done' });
  Object.assign(run, { finishedAt: new Date(now()).toISOString() });
  hist = pushRun(hist, run);
  try {
    await deps.saveHistory(hist);
  } catch {
    // 기록 저장만 실패: 결과는 화면에 보인다
  }
  return run;
}

/** 되돌릴 수 있는 실행: 가장 최근에 실제로 바꾼(시험 아님) 것 */
export function rollbackTargetRun(h: ISaHistory | undefined): ISaRun | undefined {
  return (h ? h.runs : []).find((r) => !r.test && !r.rolledBackAt && r.status !== 'running' && r.items.some((x) => x.status === 'done'));
}

/**
 * 되돌리기: 주소는 지금 값이 '바꾼 값' 그대로일 때만 옛 주소로, 그룹은 넣은 것 빼고 뺀 것 넣고, 만든 계정은 지운다(휴지통 30일 보관).
 * 비밀번호는 되돌릴 수 없다.
 */
export async function rollbackSaRun(deps: ISaDeps, at: string, opts: { deleteCreated: boolean }): Promise<ISaRun> {
  const h = await deps.loadHistory();
  const run = (h ? h.runs : []).find((r) => r.at === at);
  if (!run) throw new Error('되돌릴 기록을 찾지 못했습니다.');
  const busy = othersRunning(h, deps.me.mail, (deps.now || Date.now)());
  if (busy) throw new SaBusyError(busy);
  const todo = run.items.filter((x) => x.status === 'done');
  let done = 0;
  const tick = (t: string): void => {
    done++;
    if (deps.onProgress) deps.onProgress(done, todo.length, t);
  };
  // 그룹 먼저(넣은 것 빼기·뺀 것 넣기)
  for (const it of todo.filter((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove')) {
    try {
      if (it.kind === 'groupAdd') await deps.call('DELETE', `/groups/${it.groupId}/members/${it.userId}/$ref`);
      else await deps.call('POST', `/groups/${it.groupId}/members/$ref`, { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${it.userId}` });
      Object.assign(it, { status: 'rolledBack' });
    } catch (e) {
      const st = (e as { status?: number }).status;
      const msg = errText(e);
      if ((it.kind === 'groupAdd' && st === 404) || (it.kind === 'groupRemove' && /already exist/i.test(msg))) it.status = 'rolledBack';
      else {
        Object.assign(it, { status: 'rollbackFailed' });
        Object.assign(it, { error: msg });
      }
    }
    tick(it.label);
  }
  // 주소: 바꾼 순서의 반대로
  for (const it of todo.filter((x) => x.kind === 'rename').reverse()) {
    try {
      const u = await deps.call<{ userPrincipalName: string; displayName: string }>('GET', `/users/${it.userId}?$select=userPrincipalName,displayName`);
      if (lower(u.userPrincipalName) !== lower(it.after && it.after.upn)) {
        Object.assign(it, { status: 'rollbackFailed' });
        Object.assign(it, { error: `그사이 주소가 ${u.userPrincipalName}(으)로 바뀌어 건너뜀` });
      } else {
        const body: Record<string, unknown> = { userPrincipalName: it.before && it.before.upn };
        if (it.before && it.before.displayName && u.displayName === (it.after && it.after.displayName)) body.displayName = it.before.displayName;
        await deps.call('PATCH', `/users/${it.userId}`, body);
        try {
          await deps.call('PATCH', `/users/${it.userId}`, { mail: it.before && it.before.upn });
        } catch {
          /* 메일은 못 돌려도 주소는 돌아감 */
        }
        Object.assign(it, { status: 'rolledBack' });
      }
    } catch (e) {
      Object.assign(it, { status: 'rollbackFailed' });
      Object.assign(it, { error: errText(e) });
    }
    tick(it.label);
  }
  if (opts.deleteCreated) {
    for (const it of todo.filter((x) => x.kind === 'create')) {
      try {
        await deps.call('DELETE', `/users/${it.userId}`);
        Object.assign(it, { status: 'rolledBack' });
      } catch (e) {
        if ((e as { status?: number }).status === 404) it.status = 'rolledBack';
        else {
          Object.assign(it, { status: 'rollbackFailed' });
          Object.assign(it, { error: errText(e) });
        }
      }
      tick(it.label);
    }
  }
  // 실패가 있으면 다시 되돌릴 수 있게 rolledBackAt을 남기지 않는다
  if (!run.items.some((x) => x.status === 'rollbackFailed')) run.rolledBackAt = new Date((deps.now || Date.now)()).toISOString();
  else run.items.filter((x) => x.status === 'rollbackFailed').forEach((x) => (x.status = 'done'));
  const latest = await deps.loadHistory();
  await deps.saveHistory(pushRun(latest, run));
  return run;
}

// ---------------- 읽기(미리 보기 재료) ----------------

async function allPages<V>(call: SaCall, path: string): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 60; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await call('GET', next);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  return out;
}

export async function loadDirStudents(call: SaCall): Promise<IDirStudent[]> {
  const all = await allPages<IDirStudent>(call, '/users?$select=id,userPrincipalName,displayName,mail,accountEnabled,usageLocation&$top=999');
  return all.filter((u) => isStudentUpn(u.userPrincipalName));
}

export async function loadClassGroups(call: SaCall): Promise<ISaGroup[]> {
  const all = await allPages<ISaGroup>(call, '/groups?$select=id,displayName,mail,mailEnabled,securityEnabled,groupTypes&$top=999');
  return all.filter((g) => !!classOfGroupName(g.displayName));
}

export async function loadMembers(call: SaCall, groupIds: string[]): Promise<{ [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] }> {
  const out: { [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] } = {};
  const ids = groupIds.slice();
  await pool(ids, 4, async (id) => {
    out[id] = await allPages(call, `/groups/${id}/members/microsoft.graph.user?$select=id,userPrincipalName,displayName&$top=999`);
  });
  return out;
}

export async function loadSkus(call: SaCall): Promise<ISaSku[]> {
  const r = await call<{ value: { skuId: string; skuPartNumber: string; consumedUnits: number; prepaidUnits?: { enabled?: number }; capabilityStatus?: string }[] }>('GET', '/subscribedSkus');
  return sortSkus(
    (r.value || [])
      .filter((s) => s.capabilityStatus !== 'Suspended' && s.capabilityStatus !== 'Deleted')
      .map((s) => ({ skuId: s.skuId, skuPartNumber: s.skuPartNumber, consumed: s.consumedUnits || 0, enabled: (s.prepaidUnits && s.prepaidUnits.enabled) || 0 }))
  );
}

/** 결과 엑셀(담임께 나눠 줄 계정 목록: 비밀번호는 넣지 않음) 줄 */
export function resultRows(plan: ISaPlan, run?: ISaRun): string[][] {
  const st: { [label: string]: ISaItem } = {};
  (run ? run.items : []).forEach((x) => {
    if (x.kind === 'rename' || x.kind === 'create') st[x.label] = x;
  });
  const label: { [k: string]: string } = { keep: '그대로', rename: '주소 바꿈', create: '새로 만듦', unmatched: '못 찾음', conflict: '확인 필요' };
  const res: { [k: string]: string } = { done: '완료', failed: '실패', simulated: '시험(바꾸지 않음)', skipped: '건너뜀', todo: '하지 않음', rolledBack: '되돌림', rollbackFailed: '되돌리기 실패' };
  return plan.students
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls || a.num - b.num)
    .map((s) => {
      const it = st[`${s.id} ${s.name}`];
      return [String(s.grade), String(s.cls), String(s.num), s.name, s.toUpn, s.fromUpn && s.action === 'rename' ? s.fromUpn : '', label[s.action], it ? res[it.status] : s.action === 'keep' ? '그대로' : '', (it && (it.error || it.note)) || s.why || ''];
    });
}
export const RESULT_HEADERS = ['학년', '반', '번호', '이름', '새 계정', '이전 계정', '할 일', '결과', '메모'];
