import { IMailOp } from './exoRunner';
import { loadManagers, setManager, MANAGER_EXPAND } from './accountSync';
import { isStatus } from './graph';
import { isNoStudentGroup, latestNoStudentTeamIds, noStudentGroupText } from './noStudentGroups';
import { IDirStudent, ISaGroup, ISaPerson, ISaPlan, ISaSku, ISaStudent, SaProfile, SaProfileField, SA_PROFILE_LABEL, classOfGroup, idOfUpn, isStudentUpn, licViaGroupOnly, personMail, profileBody, profileOfDir, renameOrder, skuName, sortSkus, splitKoreanName } from './studentAccounts';

/**
 * 학생 계정(M365) 실제 바꾸기·되돌리기.
 * 흐름: 진행 중인 다른 실행 확인(마지막 기록 뒤 30분) → 기록을 'running'으로 먼저 저장(바꾸기 전 값) → 주소 바꾸기(+비밀번호)
 *       → 새 계정 만들기·라이선스 → 그룹 빼기·넣기 → 다시 읽어 확인 → done/failed 저장.
 * 중간에 끊겨도 미리 보기를 다시 만들면 끝난 것은 '그대로'로 보여 이어서 할 수 있고, 끊긴 기록도 되돌릴 수 있다.
 * 테스트 주소에서는 아무것도 바꾸지 않고 '시험(바꾸지 않음)'으로만 기록한다.
 * 대표 비밀번호는 기록에 남기지 않는다.
 */

export const SA_SCOPES = [
  'https://graph.microsoft.com/User.ReadWrite.All',
  'https://graph.microsoft.com/GroupMember.ReadWrite.All',
  'https://graph.microsoft.com/LicenseAssignment.ReadWrite.All',
  'https://graph.microsoft.com/User-PasswordProfile.ReadWrite.All'
];
export const SA_HISTORY_FILE = '학생 계정 바꾸기 기록.json';
export const SA_LOCK_MS = 30 * 60 * 1000;
/** 실제 실행 기록 보관 수(시험 기록은 따로 SA_KEEP_TEST개) */
export const SA_KEEP_RUNS = 10;
export const SA_KEEP_TEST = 5;

export type SaCall = <T>(method: string, path: string, body?: unknown) => Promise<T>;

export type SaItemKind = 'rename' | 'create' | 'groupAdd' | 'groupRemove' | 'license' | 'profile' | 'manager';
export interface ISaItem {
  kind: SaItemKind;
  /** '학번 이름'(학생 작업) 또는 그룹 이름 */
  label: string;
  /** 그룹 작업의 학생 이름 */
  who?: string;
  userId?: string;
  groupId?: string;
  /** 바꾸기 전 값 */
  before?: { upn?: string; mail?: string; displayName?: string; department?: string };
  /** 바꾼 값 */
  after?: { upn?: string; mail?: string; displayName?: string; department?: string };
  status: 'todo' | 'done' | 'failed' | 'simulated' | 'skipped' | 'rolledBack' | 'rollbackFailed';
  error?: string;
  /** 다시 읽어 확인한 결과(옛 주소 별칭 등)·참고 */
  note?: string;
  /** 일은 했지만 덜 된 것(라이선스·비밀번호·메일 주소 못 바꿈) */
  warn?: boolean;
  /** 이번 실행이 만든 계정이 아니라 이미 있던 계정을 이어받음(되돌리기 때 지우지 않음) */
  adopted?: boolean;
  /** 라이선스: 넣을·뺄 구독 id(새 계정은 만들 때 넣을 것) */
  licAdd?: string[];
  licRemove?: string[];
  /** 라이선스 넣기 전에 사용 위치(국가)를 넣어야 함 */
  noLocation?: boolean;
  /** 계정 정보(성·이름·표시 이름·직함·부서·사무실·사무실 전화): 바꾸기 전·뒤 값(바꾸는 칸만) */
  pBefore?: SaProfile;
  pAfter?: SaProfile;
  /** 관리자(매니저): 바꾸기 전·뒤 메일(''= 없음)과 계정 id */
  mBefore?: string;
  mAfter?: string;
  mIds?: { [mail: string]: string };
}

export interface ISaRun {
  at: string;
  /** 마지막으로 기록을 저장한 때(진행 중 확인용) */
  updatedAt?: string;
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
  /** 되돌리는 중(끝나면 지움) */
  rollbackStartedAt?: string;
  /** 마지막 기록 저장이 끝내 안 됨(화면에서 알림. 기록은 '진행 중'으로 남아 있을 수 있음) */
  saveFailed?: boolean;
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
  /** 앱을 열 때 읽은 '학생을 넣을 수 없는 팀' id(noStudentTeamIds). 그룹에 넣기 직전에 설정을 다시 읽어 더한다(12회차 g1) */
  noStudentTeams?: readonly string[];
}

export interface ISaOptions {
  /** 학교 대표 비밀번호(저장하지 않음). 새 계정을 만들거나 초기화할 때만 필요 */
  password?: string;
  /** 재학생(주소 바꾸는 학생) 비밀번호도 대표 비밀번호로 초기화 */
  resetPassword: boolean;
  skuId?: string;
  usageLocation?: string;
  /** 내가 시작해 끝나지 않은 실행이 30분 안에 있어도 진행(화면에서 한 번 더 물은 뒤) */
  force?: boolean;
}

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const statusOf = (e: unknown): number | undefined => (e as { status?: number }).status;

/** Graph 오류를 선생님이 읽을 한국어로 */
export function saErrText(e: unknown): string {
  const st = statusOf(e);
  const raw = String((e as { message?: string }).message || e);
  if (/already exist/i.test(raw) && /proxyAddresses|userPrincipalName|same value/i.test(raw)) return '같은 주소(또는 별칭)를 다른 계정이 이미 쓰고 있습니다.';
  if (/password/i.test(raw) && /complex|policy|banned|strength|history/i.test(raw)) return '대표 비밀번호가 Microsoft 비밀번호 규칙(금지어·복잡도)에 맞지 않습니다. 다른 비밀번호로 해 주세요.';
  if (/quota|not enough licenses|no available licenses/i.test(raw)) return '남은 라이선스가 없습니다.';
  if (/usage ?location/i.test(raw)) return '사용 위치(국가)가 없어 라이선스를 넣지 못했습니다.';
  if (st === 0 || /network|Failed to fetch/i.test(raw)) return '인터넷 연결이 끊겼습니다.';
  if (st === 401) return '로그인이 만료되었습니다. 앱을 닫았다 다시 열어 주세요.';
  if (st === 403) return '권한이 없습니다(권한 동의 또는 사용자 관리자 역할이 필요합니다).';
  if (st === 404) return '계정이나 그룹을 찾지 못했습니다(지워졌거나 아직 반영 전).';
  if (st === 429 || st === 503 || st === 504) return 'Microsoft 서버가 바빠 처리하지 못했습니다. 잠시 뒤 다시 해 주세요.';
  if (st && st >= 500) return `Microsoft 서버 오류(${st})입니다. 잠시 뒤 다시 해 주세요.`;
  return `처리하지 못했습니다${st ? `(오류 ${st})` : ''}: ${raw.slice(0, 160)}`;
}
const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));
const lastTouch = (r: ISaRun): number => Date.parse(r.updatedAt || r.at);

/** 30분 안에 기록이 저장된, 끝나지 않은 다른 실행(내가 다른 창에서 시작한 것도 포함). exceptAt은 지금 이 실행 */
const busyRun = (r: ISaRun): boolean => r.status === 'running' || !!(r.rollbackStartedAt && !r.rolledBackAt);
export function runningNow(h: ISaHistory | undefined, now: number, exceptAt?: string): ISaRun | undefined {
  return (h ? h.runs : []).find((r) => busyRun(r) && r.at !== exceptAt && now - lastTouch(r) < SA_LOCK_MS);
}
/** 다른 관리자가 진행 중인 실행(예전 이름 그대로 둠) */
export function othersRunning(h: ISaHistory | undefined, me: string, now: number): ISaRun | undefined {
  return (h ? h.runs : []).find((r) => busyRun(r) && lower(r.by) !== lower(me) && now - lastTouch(r) < SA_LOCK_MS);
}

/** 기록 넣기: 최근 순, 실제 실행 10개·시험 5개까지 */
export function pushRun(h: ISaHistory | undefined, run: ISaRun): ISaHistory {
  const all = [run].concat((h ? h.runs : []).filter((r) => r.at !== run.at)).sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
  const real = all.filter((r) => !r.test).slice(0, SA_KEEP_RUNS);
  const test = all.filter((r) => r.test).slice(0, SA_KEEP_TEST);
  return { runs: all.filter((r) => real.indexOf(r) >= 0 || test.indexOf(r) >= 0) };
}

/**
 * 새 계정을 만들며 넣기로 한 라이선스를 넣지 못했을 수 있는 계정 주소(소문자): 라이선스만 실패했거나, 만들다가 창이 닫힌 실행의 계정.
 * 실제로 라이선스가 없는지는 미리 보기(buildPlan)가 지금 계정을 보고 정한다
 */
export function unlicensedUpns(h: ISaHistory | undefined): string[] {
  const out: string[] = [];
  (h ? h.runs : [])
    .filter((r) => !r.test && !r.rolledBackAt)
    .forEach((r) =>
      r.items.forEach((x) => {
        if (x.kind !== 'create' || x.status === 'rolledBack' || !(x.licAdd ? x.licAdd.length : r.skuId)) return;
        const upn = lower(x.after && x.after.upn);
        if ((r.status === 'running' || x.status !== 'done' || x.warn) && upn && out.indexOf(upn) < 0) out.push(upn);
      })
    );
  return out;
}

/** 실행 전에 만들 항목 목록(바꾸기 전 값 포함) */
export function itemsOf(plan: ISaPlan): ISaItem[] {
  const items: ISaItem[] = [];
  renameOrder(plan.students).order.forEach((s) =>
    items.push({
      kind: 'rename',
      label: `${s.id} ${s.name}`,
      userId: s.userId,
      before: { upn: s.fromUpn, mail: s.fromMail, displayName: s.fromDisplay, department: s.fromDepartment },
      after: { upn: s.toUpn, mail: s.toUpn, displayName: s.toDisplay, department: (s.profile && s.profile.department) || `${s.grade}학년 ${s.cls}반` },
      status: 'todo'
    })
  );
  plan.students
    .filter((s) => s.action === 'create')
    .forEach((s) => items.push({ kind: 'create', label: `${s.id} ${s.name}`, after: { upn: s.toUpn, displayName: s.toDisplay }, licAdd: s.licWant, status: 'todo' }));
  (plan.profiles || []).forEach((p) =>
    items.push({ kind: 'profile', label: `${p.id} ${p.name}`, userId: p.userId, pBefore: { ...p.before }, pAfter: { ...p.after }, after: { upn: p.upn }, status: 'todo' })
  );
  (plan.managers || []).forEach((m) => {
    const ids: { [mail: string]: string } = {};
    if (m.before && m.beforeId) ids[m.before] = m.beforeId;
    if (m.after && m.afterId) ids[m.after] = m.afterId;
    items.push({ kind: 'manager', label: `${m.id} ${m.name}`, userId: m.userId, mBefore: m.before, mAfter: m.after, mIds: ids, after: { upn: m.upn }, status: 'todo' });
  });
  (plan.licenses || []).forEach((l) =>
    items.push({ kind: 'license', label: `${l.id} ${l.name}`, userId: l.userId, licAdd: l.add, licRemove: l.remove, noLocation: l.noLocation, after: { upn: l.upn }, status: 'todo' })
  );
  // 메일 그룹(배포 목록)은 Graph로 바꿀 수 없어 실행 항목에 넣지 않는다(Exchange 명령 파일로)
  plan.groups.filter((g) => !g.exchange).forEach((g) => {
    g.remove.forEach((m) => items.push({ kind: 'groupRemove', label: g.groupName, who: m.name, groupId: g.groupId, userId: m.userId, before: { upn: m.upn, displayName: m.name }, status: 'todo' }));
    g.add.forEach((m) => items.push({ kind: 'groupAdd', label: g.groupName, who: m.name, groupId: g.groupId, userId: m.userId, after: { upn: m.upn, displayName: m.name }, status: 'todo' }));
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
  public mine: boolean;
  constructor(public run: ISaRun, mine: boolean) {
    super(
      mine
        ? `${new Date(run.at).toTimeString().slice(0, 5)}에 시작한 학생 계정 바꾸기가 다른 창에서 아직 진행 중일 수 있습니다. 그 창을 닫았다면 계속해도 됩니다.`
        : `${run.byName || run.by} 선생님이 ${new Date(run.at).toTimeString().slice(0, 5)}에 시작한 학생 계정 바꾸기가 아직 진행 중일 수 있습니다. 마지막 기록에서 30분이 지나면 다시 할 수 있습니다.`
    );
    this.mine = mine;
    Object.setPrototypeOf(this, SaBusyError.prototype);
  }
}

const PROFILE_SELECT = 'surname,givenName,displayName,jobTitle,department,officeLocation,businessPhones';
/** 새 계정 만들기 본문 */
export function createBody(s: Pick<ISaStudent, 'toUpn' | 'toDisplay' | 'grade' | 'cls' | 'profile'> & { name?: string }, password: string, usageLocation: string): Record<string, unknown> {
  // 성·이름 칸을 둘 다 비웠으면 명단 이름으로 나눠 채움(학적변동 계정 만들기와 같게)
  const sp = s.profile && (s.profile.surname !== undefined || s.profile.givenName !== undefined) ? undefined : splitKoreanName(s.name || '');
  const p: SaProfile = { ...(sp && sp.surname ? sp : {}), ...(s.profile || {}) };
  const b: Record<string, unknown> = {
    accountEnabled: true,
    displayName: s.toDisplay,
    mailNickname: s.toUpn.split('@')[0],
    userPrincipalName: s.toUpn,
    usageLocation,
    // 연락처의 '국가 또는 지역'(1.96.0): 사용 위치가 대한민국이면 함께
    ...(String(usageLocation || '').toUpperCase() === 'KR' ? { country: '대한민국' } : {}),
    jobTitle: p.jobTitle || '학생',
    department: p.department || `${s.grade}학년 ${s.cls}반`,
    passwordProfile: { password, forceChangePasswordNextSignIn: true }
  };
  if (p.surname) b.surname = p.surname;
  if (p.givenName) b.givenName = p.givenName;
  if (p.officeLocation) b.officeLocation = p.officeLocation;
  if (p.businessPhones) b.businessPhones = [p.businessPhones];
  return b;
}

/** 비밀번호가 필요한지(새 계정이 있거나, 초기화를 켜고 주소 바꿀 학생이 있을 때) */
export function needsPassword(plan: ISaPlan, resetPassword: boolean): boolean {
  return plan.students.some((s) => s.action === 'create' || (resetPassword && s.action === 'rename'));
}

/** PC 시계와 Microsoft 서버 시계 차이 허용 */
const CLOCK_SKEW_MS = 2 * 60 * 1000;
const isTransient = (e: unknown): boolean => {
  const st = statusOf(e);
  return st === undefined || st === 0 || st >= 500;
};

export async function applySaPlan(deps: ISaDeps, plan: ISaPlan, opts: ISaOptions, trial?: boolean): Promise<ISaRun> {
  const now = deps.now || Date.now;
  const before = await deps.loadHistory();
  const busy = runningNow(before, now());
  if (busy && (lower(busy.by) !== lower(deps.me.mail) || !opts.force)) throw new SaBusyError(busy, lower(busy.by) === lower(deps.me.mail));
  if (needsPassword(plan, opts.resetPassword) && !opts.password) throw new Error('새 계정을 만들거나 비밀번호를 초기화하려면 학교 대표 비밀번호를 입력해 주세요.');
  const reset = opts.resetPassword && !!opts.password;
  const items = itemsOf(plan);
  const startedAt = new Date(now()).toISOString();
  const run: ISaRun = {
    at: startedAt,
    updatedAt: startedAt,
    by: deps.me.mail,
    byName: deps.me.name,
    year: plan.year,
    trial,
    test: deps.test || undefined,
    resetPassword: reset,
    skuId: opts.skuId,
    status: 'running',
    items
  };
  // 바꾸기 전 값을 먼저 저장(실패하면 아무것도 바꾸지 않는다)
  let hist = pushRun(before, run);
  await deps.saveHistory(hist);
  const total = items.length;
  let done = 0;
  const tick = (text: string): void => {
    done++;
    if (deps.onProgress) deps.onProgress(done, total, text);
  };
  const waits = deps.waitMs || [2000, 5000, 10000];
  let lastSave = now();
  const save = async (force?: boolean): Promise<void> => {
    if (!force && now() - lastSave < 15000) return;
    lastSave = now();
    // 마지막 저장은 몇 번 다시 해 본다(안 되면 '진행 중'으로 남아 30분 동안 막히고 되돌리기 판단이 틀어짐)
    for (let k = 0; k < (force ? 4 : 1); k++) {
      if (k) await sleep(waits[k - 1] || 0);
      Object.assign(run, { updatedAt: new Date(now()).toISOString(), saveFailed: undefined });
      try {
        // 다른 실행 기록을 지우지 않게 최신 기록에 끼워 넣는다
        const latest = await deps.loadHistory();
        hist = pushRun(latest || hist, run);
        await deps.saveHistory(hist);
        return;
      } catch {
        if (force) Object.assign(run, { saveFailed: true });
      }
    }
  };
  const studentByUpn: { [u: string]: ISaStudent } = {};
  plan.students.forEach((s) => (studentByUpn[s.toUpn] = s));
  /** 만든 계정 주소 → id(그룹 넣기에 씀) */
  const createdId: { [u: string]: string } = {};
  const failedUser: { [u: string]: boolean } = {};
  const setItem = (it: ISaItem, patch: Partial<ISaItem>): void => {
    Object.assign(it, patch);
  };
  const addNote = (it: ISaItem, text: string, warn?: boolean): void => setItem(it, { note: it.note ? `${it.note} · ${text}` : text, warn: it.warn || warn || undefined });

  // 1) 주소 바꾸기(순서대로: 새 주소를 지금 쓰는 계정이 먼저 비킨다)
  for (const it of items.filter((x) => x.kind === 'rename')) {
    const to = it.after as { upn: string; displayName?: string; department?: string };
    if (deps.test) {
      setItem(it, { status: 'simulated' });
      tick(it.label);
      continue;
    }
    // 미리 보기 뒤에 주소가 바뀐 계정은 건드리지 않는다(엉뚱한 계정 바꾸기 막기)
    let nowUpn: string | undefined;
    try {
      nowUpn = (await deps.call<{ userPrincipalName: string }>('GET', `/users/${it.userId}?$select=userPrincipalName`)).userPrincipalName;
    } catch (e) {
      setItem(it, { status: 'failed', error: saErrText(e) });
      tick(it.label);
      await save();
      continue;
    }
    if (!nowUpn) {
      setItem(it, { status: 'failed', error: '계정을 다시 읽지 못해 건너뜀' });
      tick(it.label);
      await save();
      continue;
    }
    if (lower(nowUpn) === lower(to.upn)) {
      setItem(it, { status: 'skipped', note: '이미 새 주소였음' });
      tick(it.label);
      await save();
      continue;
    }
    if (it.before && it.before.upn && lower(nowUpn) !== lower(it.before.upn)) {
      setItem(it, { status: 'failed', error: `미리 보기 뒤에 주소가 ${nowUpn}(으)로 바뀌어 건너뜀(미리 보기를 다시 만들어 주세요)` });
      tick(it.label);
      await save();
      continue;
    }
    try {
      const body: Record<string, unknown> = { userPrincipalName: to.upn };
      if (to.displayName && it.before && to.displayName !== it.before.displayName) body.displayName = to.displayName;
      if (to.department && (!it.before || to.department !== it.before.department)) body.department = to.department;
      await deps.call('PATCH', `/users/${it.userId}`, body);
      setItem(it, { status: 'done' });
    } catch (e) {
      // 응답만 끊겼을 수 있다: 다시 읽어 새 주소면 된 것으로
      let ok = false;
      if (isTransient(e)) {
        try {
          const u = await deps.call<{ userPrincipalName: string }>('GET', `/users/${it.userId}?$select=userPrincipalName`);
          ok = lower(u.userPrincipalName) === lower(to.upn);
        } catch {
          ok = false;
        }
      }
      if (ok) setItem(it, { status: 'done' });
      else setItem(it, { status: 'failed', error: saErrText(e) });
    }
    if (it.status === 'done') {
      // 기본 메일 주소도 새 주소로(옛 주소는 별칭으로 남음). 안 되면 Exchange가 나중에 바꾸는지 '다시 확인'으로 본다
      try {
        await deps.call('PATCH', `/users/${it.userId}`, { mail: to.upn });
      } catch {
        addNote(it, '메일 기본 주소는 바로 바꾸지 못했습니다(몇 분~몇 시간 뒤 자동으로 바뀔 수 있어 기록의 「다시 확인」으로 보세요)');
      }
      if (reset) {
        try {
          await deps.call('PATCH', `/users/${it.userId}`, { passwordProfile: { password: opts.password, forceChangePasswordNextSignIn: true } });
        } catch (e) {
          addNote(it, `비밀번호 초기화 실패: ${saErrText(e)}`, true);
        }
      }
    }
    tick(it.label);
    await save();
  }

  // 1-1) 계정 정보(성·이름·표시 이름·직함·부서·사무실·사무실 전화): 미리 볼 때 값과 지금 값이 같은 칸만 바꾼다(그사이 누가 고친 칸은 덮어쓰지 않음)
  await pool(
    items.filter((x) => x.kind === 'profile'),
    3,
    async (it) => {
      if (deps.test) setItem(it, { status: 'simulated' });
      else if (items.some((x) => x.kind === 'rename' && x.userId === it.userId && x.status === 'failed')) setItem(it, { status: 'skipped', error: '주소 바꾸기가 실패해 계정 정보도 바꾸지 않음' });
      else {
        try {
          const want = it.pAfter || {};
          const fields = Object.keys(want) as SaProfileField[];
          const u = await deps.call<IDirStudent>('GET', `/users/${it.userId}?$select=${PROFILE_SELECT}`);
          const cur = profileOfDir(u);
          const send: SaProfile = {};
          const moved: string[] = [];
          fields.forEach((f) => {
            if (cur[f] === want[f]) return;
            if (it.pBefore && cur[f] !== (it.pBefore[f] || '')) moved.push(f);
            else send[f] = want[f];
          });
          if (Object.keys(send).length) await deps.call('PATCH', `/users/${it.userId}`, profileBody(send));
          setItem(it, { status: Object.keys(send).length || !moved.length ? 'done' : 'skipped' });
          if (moved.length) addNote(it, `그사이 누가 ${moved.map((f) => SA_PROFILE_LABEL[f as SaProfileField]).join('·')}을(를) 바꿔 두어 그 칸은 덮어쓰지 않음`, true);
        } catch (e) {
          setItem(it, { status: 'failed', error: saErrText(e) });
        }
      }
      tick(it.label);
      await save();
    }
  );

  // 2) 재학생 라이선스: 넣기·빼기를 한 번에(한쪽만 되는 일이 없게). 새 계정보다 먼저, 빼기만 하는 학생부터(남는 수량을 먼저 확보)
  await pool(
    items.filter((x) => x.kind === 'license').sort((x, y) => Number(!!(x.licAdd || []).length) - Number(!!(y.licAdd || []).length)),
    3,
    async (it) => {
      if (deps.test) setItem(it, { status: 'simulated' });
      else {
        try {
          if (it.noLocation) await deps.call('PATCH', `/users/${it.userId}`, { usageLocation: opts.usageLocation || 'KR' });
          await deps.call('POST', `/users/${it.userId}/assignLicense`, { addLicenses: (it.licAdd || []).map((skuId) => ({ skuId, disabledPlans: [] })), removeLicenses: it.licRemove || [] });
          setItem(it, { status: 'done' });
        } catch (e) {
          // 응답만 끊겼을 수 있다: 다시 읽어 원하는 대로면 된 것으로
          let ok = false;
          if (isTransient(e)) {
            try {
              const u = await deps.call<{ assignedLicenses?: { skuId: string }[]; licenseAssignmentStates?: { skuId: string; assignedByGroup?: string }[] }>(
                'GET',
                `/users/${it.userId}?$select=assignedLicenses,licenseAssignmentStates`
              );
              const has = (u.assignedLicenses || []).map((l) => lower(l.skuId));
              // 뺀 것은 '직접 받은 것'이 없어졌는지로 본다(같은 라이선스를 그룹으로도 받으면 목록에는 남음)
              const direct = (x: string): boolean =>
                u.licenseAssignmentStates ? u.licenseAssignmentStates.some((t) => lower(t.skuId) === lower(x) && !t.assignedByGroup) : has.indexOf(lower(x)) >= 0;
              ok = (it.licAdd || []).every((x) => has.indexOf(lower(x)) >= 0) && (it.licRemove || []).every((x) => !direct(x));
            } catch {
              ok = false;
            }
          }
          if (ok) setItem(it, { status: 'done' });
          else setItem(it, { status: 'failed', error: saErrText(e) });
        }
      }
      tick(it.label);
      await save();
    }
  );

  // 2-1) 새 계정 만들기 + 라이선스
  await pool(
    items.filter((x) => x.kind === 'create'),
    3,
    async (it) => {
      const s = studentByUpn[lower((it.after as { upn: string }).upn)];
      if (deps.test) {
        setItem(it, { status: 'simulated' });
        tick(it.label);
        return;
      }
      try {
        const u = await deps.call<{ id: string }>('POST', '/users', createBody(s, opts.password as string, opts.usageLocation || 'KR'));
        createdId[s.toUpn] = u.id;
        setItem(it, { status: 'done', userId: u.id });
      } catch (e) {
        // 응답만 끊긴 경우(네트워크·서버 오류)에만 같은 주소 계정을 이어받는다. '이미 있음' 같은 거절은 남의 계정일 수 있어 실패로
        let adoptedId: string | undefined;
        if (isTransient(e)) {
          try {
            const u = await deps.call<{ id: string; createdDateTime?: string }>('GET', `/users/${encodeURIComponent(s.toUpn)}?$select=id,createdDateTime`);
            // 만든 때가 이번 실행 뒤(PC 시계 차이 2분 허용)인 계정만. 만든 때를 모르면 남의 계정일 수 있어 이어받지 않음
            if (u.createdDateTime && Date.parse(u.createdDateTime) >= Date.parse(startedAt) - CLOCK_SKEW_MS) adoptedId = u.id;
          } catch {
            adoptedId = undefined;
          }
        }
        if (adoptedId) {
          createdId[s.toUpn] = adoptedId;
          setItem(it, { status: 'done', userId: adoptedId, note: '만들기 응답은 끊겼지만 계정이 만들어져 있어 이어서 진행했습니다.' });
        } else {
          setItem(it, { status: 'failed', error: saErrText(e) });
          failedUser[s.toUpn] = true;
        }
      }
      // '라이선스' 칸이 있으면 그것(비었으면 넣지 않음), 없으면 화면에서 고른 것
      const createSkus = it.licAdd ? it.licAdd : opts.skuId ? [opts.skuId] : [];
      if (it.status === 'done' && createSkus.length) {
        for (let k = 0; ; k++) {
          try {
            await deps.call('POST', `/users/${it.userId}/assignLicense`, { addLicenses: createSkus.map((skuId) => ({ skuId, disabledPlans: [] })), removeLicenses: [] });
            break;
          } catch (e) {
            // 막 만든 계정이 아직 안 퍼진 경우(404 또는 '없음')만 기다렸다 다시. 수량 부족 같은 거절은 바로 알림
            const st = statusOf(e);
            const notYet = st === 404 || (st === 400 && /does not exist|not found/i.test(String((e as { message?: string }).message)));
            if (notYet && k < waits.length) {
              await sleep(waits[k]);
              continue;
            }
            addNote(it, `계정은 만들었지만 라이선스를 넣지 못했습니다: ${saErrText(e)}`, true);
            break;
          }
        }
      }
      tick(it.label);
      await save();
    }
  );

  // 2-2) 관리자(매니저): 새 계정은 만든 뒤. 지금 관리자가 미리 볼 때 값일 때만 바꾼다(그사이 누가 고쳤으면 덮어쓰지 않음)
  await pool(
    items.filter((x) => x.kind === 'manager'),
    3,
    async (it) => {
      const upn = lower(it.after && it.after.upn);
      if (!it.userId && createdId[upn]) setItem(it, { userId: createdId[upn] });
      if (deps.test) setItem(it, { status: 'simulated' });
      else if (!it.userId || failedUser[upn]) setItem(it, { status: 'skipped', error: '계정 만들기가 실패해 관리자도 정하지 않음' });
      else if (items.some((x) => x.kind === 'rename' && x.userId === it.userId && x.status === 'failed')) setItem(it, { status: 'skipped', error: '주소 바꾸기가 실패해 관리자도 바꾸지 않음' });
      else {
        const fresh = !!createdId[upn] && createdId[upn] === it.userId;
        for (let k = 0; ; k++) {
          try {
            if (!fresh) {
              const u = await deps.call<IDirStudent>('GET', `/users/${it.userId}?$select=id&${MANAGER_EXPAND}`);
              const cur = personMail(u.manager);
              if (cur === (it.mAfter || '')) {
                setItem(it, { status: 'skipped', note: '이미 그 관리자였음' });
                break;
              }
              if (cur !== (it.mBefore || '')) {
                setItem(it, { status: 'skipped', note: `그사이 누가 관리자를 ${cur || '(없음)'}(으)로 바꿔 두어 덮어쓰지 않음`, warn: true });
                break;
              }
            }
            await setManager(deps.call, it.userId as string, it.mAfter || '', it.mIds);
            setItem(it, { status: 'done' });
            break;
          } catch (e) {
            // 막 만든 계정이 아직 안 퍼졌으면 기다렸다 다시
            if (fresh && statusOf(e) === 404 && k < waits.length) {
              await sleep(waits[k]);
              continue;
            }
            setItem(it, { status: 'failed', error: `관리자(매니저): ${saErrText(e)}` });
            break;
          }
        }
      }
      tick(it.label);
      await save();
    }
  );

  // 3) 그룹: 넣기 먼저, 빼기 나중(넣기가 실패한 학생은 옛 반에서 빼지 않음)
  const addFailed: { [uid: string]: boolean } = {};
  // 학생을 넣을 수 없는 팀(그룹)은 넣기 직전 최신 목록으로 다시 막는다(미리 보기 뒤 관리자가 더했거나 화면을 거치지 않은 계획도, 12회차 g1)
  const noStudent = items.some((x) => x.kind === 'groupAdd') ? await latestNoStudentTeamIds(deps.noStudentTeams) : [];
  await pool(
    items.filter((x) => x.kind === 'groupAdd'),
    4,
    async (it) => {
      const upn = lower(it.after && it.after.upn);
      const fresh = !it.userId && !!createdId[upn];
      if (!it.userId) setItem(it, { userId: createdId[upn] });
      if (isNoStudentGroup(it.groupId, noStudent)) {
        setItem(it, { status: 'failed', error: noStudentGroupText(it.label) });
        if (it.userId) addFailed[it.userId] = true;
      } else if (deps.test) setItem(it, { status: 'simulated' });
      else if (!it.userId || failedUser[upn]) setItem(it, { status: 'skipped', error: '계정 만들기가 실패해 넣지 않음' });
      else {
        for (let k = 0; ; k++) {
          try {
            await deps.call('POST', `/groups/${it.groupId}/members/$ref`, { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${it.userId}` });
            setItem(it, { status: 'done' });
            break;
          } catch (e) {
            const msg = String((e as { message?: string }).message || '');
            if (/already exist/i.test(msg)) {
              setItem(it, { status: 'skipped', note: '이미 들어 있었음' });
              break;
            }
            // 막 만든 계정은 그룹에 바로 안 들어갈 수 있다(아직 안 퍼짐)
            const st = statusOf(e);
            if (fresh && (st === 404 || st === 400) && k < waits.length) {
              await sleep(waits[k]);
              continue;
            }
            setItem(it, { status: 'failed', error: saErrText(e) });
            if (it.userId) addFailed[it.userId] = true;
            break;
          }
        }
      }
      tick(`${it.label} ${it.who || ''}`);
      await save();
    }
  );

  await pool(
    items.filter((x) => x.kind === 'groupRemove'),
    4,
    async (it) => {
      if (deps.test) setItem(it, { status: 'simulated' });
      else if (it.userId && addFailed[it.userId]) setItem(it, { status: 'skipped', error: '새 반 그룹에 넣지 못해 옛 반 그룹에 남겨 두었습니다(어느 반 그룹에도 없는 일이 없게)' });
      else {
        try {
          await deps.call('DELETE', `/groups/${it.groupId}/members/${it.userId}/$ref`);
          setItem(it, { status: 'done' });
        } catch (e) {
          // 404: 이미 빠져 있었거나, 첫 요청은 처리됐는데 응답이 끊겨 다시 보낸 요청이 받은 것. 미리 보기 때는 회원이었으니 되돌리기 대상으로 둔다
          if (statusOf(e) === 404) setItem(it, { status: 'done', note: '이미 빠져 있었음' });
          else setItem(it, { status: 'failed', error: saErrText(e) });
        }
      }
      tick(`${it.label} ${it.who || ''}`);
      await save();
    }
  );
  // 4) 다시 읽어 확인(주소 바꾼 계정): 새 주소인지, 옛 주소가 별칭으로 남았는지. 읽기가 늦을 수 있어 실패로 바꾸지 않고 메모만
  if (!deps.test) {
    await pool(
      items.filter((x) => x.kind === 'rename' && x.status === 'done'),
      4,
      async (it) => {
        try {
          addNote(it, await checkAlias(deps.call, it));
        } catch {
          /* 확인 실패는 결과에 영향 없음 */
        }
      }
    );
  }

  Object.assign(run, { status: items.some((x) => x.status === 'failed') ? 'failed' : 'done', finishedAt: new Date(now()).toISOString() });
  await save(true);
  return run;
}

/** 주소 바꾼 계정 하나를 다시 읽어 상태 글 */
export async function checkAlias(call: SaCall, it: ISaItem): Promise<string> {
  const u = await call<{ userPrincipalName?: string; mail?: string; proxyAddresses?: string[] }>('GET', `/users/${it.userId}?$select=userPrincipalName,mail,proxyAddresses`);
  const want = lower(it.after && it.after.upn);
  if (u.userPrincipalName && lower(u.userPrincipalName) !== want) return `지금 주소가 ${u.userPrincipalName}입니다(확인 필요)`;
  const old = lower(it.before && it.before.upn);
  const alias = (u.proxyAddresses || []).some((p) => lower(p).replace(/^smtp:/, '') === old);
  const mailOk = !u.mail || lower(u.mail) === want;
  return [alias ? '옛 주소 별칭 남음' : '옛 주소 별칭은 아직 안 보임(반영에 몇 분~몇 시간)', mailOk ? '' : `메일 기본 주소는 아직 ${u.mail}`].filter((x) => x).join(' · ');
}

/** 기록의 주소 바꾼 계정들을 다시 확인(메일·별칭 반영 뒤) */
export async function recheckRun(deps: ISaDeps, at: string): Promise<ISaRun> {
  const h = await deps.loadHistory();
  const run = (h ? h.runs : []).find((r) => r.at === at);
  if (!run) throw new Error('기록을 찾지 못했습니다.');
  await pool(
    run.items.filter((x) => x.kind === 'rename' && x.status === 'done'),
    4,
    async (it) => {
      try {
        Object.assign(it, { note: `다시 확인(${new Date((deps.now || Date.now)()).toTimeString().slice(0, 5)}): ${await checkAlias(deps.call, it)}` });
      } catch (e) {
        Object.assign(it, { note: `다시 확인 실패: ${saErrText(e)}` });
      }
    }
  );
  const latest = await deps.loadHistory();
  await deps.saveHistory(pushRun(latest, run));
  return run;
}

/** 되돌릴 수 있는 실행: 가장 최근에 실제로 바꾼(시험 아님) 것. 끊긴 실행(running)도 마지막 기록에서 30분이 지났으면 된다 */
export function rollbackTargetRun(h: ISaHistory | undefined, now: number = Date.now()): ISaRun | undefined {
  return (h ? h.runs : [])
    .filter((r) => !r.test && !r.rolledBackAt)
    .filter((r) => !busyRun(r) || now - lastTouch(r) >= SA_LOCK_MS)
    .filter((r) => r.items.some((x) => x.status === 'done' || (r.status === 'running' && x.status === 'todo')))
    .sort((a, b) => (a.at < b.at ? 1 : -1))[0];
}

/**
 * 되돌리기: 주소는 지금 값이 '바꾼 값' 그대로일 때만 옛 주소로, 그룹은 넣은 것 빼고 뺀 것 넣고, 이번에 만든 계정은 지운다(30일 보관).
 * 끊긴 실행의 '하는 중'·실패 항목도 실제 상태를 보고 되돌린다. 비밀번호는 되돌릴 수 없다.
 */
export async function rollbackSaRun(deps: ISaDeps, at: string, opts: { deleteCreated: boolean }): Promise<ISaRun> {
  const now = deps.now || Date.now;
  const h = await deps.loadHistory();
  const run = (h ? h.runs : []).find((r) => r.at === at);
  if (!run) throw new Error('되돌릴 기록을 찾지 못했습니다.');
  const busy = runningNow(h, now(), run.at) || runningNow({ runs: [run] }, now());
  if (busy) throw new SaBusyError(busy, lower(busy.by) === lower(deps.me.mail));
  // 되돌리는 동안 다른 창·관리자가 바꾸기를 시작하지 못하게 표시
  const firstStatus: ISaItem['status'][] = run.items.map((x) => x.status);
  Object.assign(run, { rollbackStartedAt: new Date(now()).toISOString(), updatedAt: new Date(now()).toISOString() });
  await deps.saveHistory(pushRun(h, run));
  // 끝까지 안 간 항목(todo·failed)도 실제로는 바뀌었을 수 있다
  const maybe = (x: ISaItem): boolean => x.status === 'done' || x.status === 'todo' || x.status === 'failed';
  const todo = run.items.filter((x) => maybe(x) && !(x.kind === 'create' && (!opts.deleteCreated || x.adopted)));
  let done = 0;
  const tick = (t: string): void => {
    done++;
    if (deps.onProgress) deps.onProgress(done, todo.length, t);
  };
  let lastSave = now();
  const save = async (force?: boolean): Promise<void> => {
    if (!force && now() - lastSave < 15000) return;
    lastSave = now();
    for (let k = 0; k < (force ? 4 : 1); k++) {
      if (k) await sleep((deps.waitMs || [2000, 5000, 10000])[k - 1] || 0);
      Object.assign(run, { updatedAt: new Date(now()).toISOString(), saveFailed: undefined });
      try {
        await deps.saveHistory(pushRun(await deps.loadHistory(), run));
        return;
      } catch {
        if (force) Object.assign(run, { saveFailed: true });
      }
    }
  };
  const ref = (uid?: string): unknown => ({ '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${uid}` });
  // 그룹 먼저(넣은 것 빼기·뺀 것 넣기). 없는 것을 빼거나 있는 것을 넣으면 이미 된 것으로
  // 뺀 것을 다시 넣을 때도 학생을 넣을 수 없는 팀(그룹)에는 넣지 않는다(12회차 g1)
  const noStudent = todo.some((x) => x.kind === 'groupRemove') ? await latestNoStudentTeamIds(deps.noStudentTeams) : [];
  for (const it of todo.filter((x) => x.kind === 'groupAdd' || x.kind === 'groupRemove')) {
    if (!it.userId) {
      Object.assign(it, { status: 'rolledBack' });
      tick(it.label);
      continue;
    }
    if (it.kind === 'groupRemove' && isNoStudentGroup(it.groupId, noStudent)) {
      Object.assign(it, { status: 'skipped', note: `다시 넣지 않음: ${noStudentGroupText(it.label)}` });
      tick(it.label);
      await save();
      continue;
    }
    try {
      if (it.kind === 'groupAdd') await deps.call('DELETE', `/groups/${it.groupId}/members/${it.userId}/$ref`);
      else await deps.call('POST', `/groups/${it.groupId}/members/$ref`, ref(it.userId));
      Object.assign(it, { status: 'rolledBack', error: undefined });
    } catch (e) {
      const msg = String((e as { message?: string }).message || '');
      if ((it.kind === 'groupAdd' && statusOf(e) === 404) || (it.kind === 'groupRemove' && /already exist/i.test(msg))) Object.assign(it, { status: 'rolledBack', error: undefined });
      // 다시 넣을 계정·그룹이 지워졌으면 되돌릴 것이 없음
      else if (it.kind === 'groupRemove' && statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined, note: '계정이나 그룹이 지워져 있어 다시 넣지 않음' });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  // 라이선스: 넣은 것 빼고 뺀 것 다시 넣기(되돌릴 때 남은 수량이 없으면 실패로 남음)
  for (const it of todo.filter((x) => x.kind === 'license')) {
    try {
      // 지금 상태를 읽어 실제로 바뀐 것만 되돌린다(끊긴·실패한 항목도)
      const u = await deps.call<{ assignedLicenses?: { skuId: string }[]; licenseAssignmentStates?: { skuId: string; assignedByGroup?: string }[] }>(
        'GET',
        `/users/${it.userId}?$select=assignedLicenses,licenseAssignmentStates`
      );
      const has = (u.assignedLicenses || []).map((l) => lower(l.skuId));
      // 뺀 것은 '직접 받은 것'이 없을 때 다시 넣는다(같은 라이선스를 그룹으로도 받으면 목록에는 남아 있음)
      const direct = (x: string): boolean =>
        u.licenseAssignmentStates ? u.licenseAssignmentStates.some((t) => lower(t.skuId) === lower(x) && !t.assignedByGroup) : has.indexOf(lower(x)) >= 0;
      const back = (it.licRemove || []).filter((x) => !direct(x));
      const off = (it.licAdd || []).filter((x) => has.indexOf(lower(x)) >= 0);
      if (back.length || off.length) await deps.call('POST', `/users/${it.userId}/assignLicense`, { addLicenses: back.map((skuId) => ({ skuId, disabledPlans: [] })), removeLicenses: off });
      Object.assign(it, { status: 'rolledBack', error: undefined });
    } catch (e) {
      if (statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined, note: '계정이 지워져 있어 되돌릴 것 없음' });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  // 계정 정보: 지금 값이 이번에 넣은 값인 칸만 바꾸기 전 값으로
  for (const it of todo.filter((x) => x.kind === 'profile')) {
    try {
      const u = await deps.call<IDirStudent>('GET', `/users/${it.userId}?$select=${PROFILE_SELECT}`);
      const cur = profileOfDir(u);
      const a = it.pAfter || {};
      const b = it.pBefore || {};
      const back: SaProfile = {};
      const moved: string[] = [];
      (Object.keys(a) as SaProfileField[]).forEach((f) => {
        if (cur[f] === (b[f] || '')) return;
        if (cur[f] === a[f]) back[f] = b[f] || '';
        else moved.push(SA_PROFILE_LABEL[f]);
      });
      if (Object.keys(back).length) await deps.call('PATCH', `/users/${it.userId}`, profileBody(back));
      Object.assign(it, { status: 'rolledBack', error: undefined, note: moved.length ? `그사이 누가 ${moved.join('·')}을(를) 다시 바꿔 두어 그대로 둠` : it.note });
    } catch (e) {
      if (statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined, note: '계정이 지워져 있어 되돌릴 것 없음' });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  // 관리자(매니저): 지금 관리자가 이번에 정한 관리자일 때만 예전 관리자로
  for (const it of todo.filter((x) => x.kind === 'manager')) {
    try {
      if (!it.userId) Object.assign(it, { status: 'rolledBack', note: '계정을 만들지 못해 되돌릴 것 없음' });
      else {
        const u = await deps.call<IDirStudent>('GET', `/users/${it.userId}?$select=id&${MANAGER_EXPAND}`);
        const cur = personMail(u.manager);
        if (cur === (it.mBefore || '')) Object.assign(it, { status: 'rolledBack', error: undefined });
        else if (cur === (it.mAfter || '')) {
          try {
            await setManager(deps.call, it.userId, it.mBefore || '', it.mIds);
            Object.assign(it, { status: 'rolledBack', error: undefined });
          } catch (e) {
            // 학생 계정은 방금 읽었으니 404는 예전 관리자 계정이 없어진 것
            Object.assign(it, { status: 'rollbackFailed', error: statusOf(e) === 404 ? `예전 관리자(매니저) ${it.mBefore} 계정을 찾지 못해 되돌리지 못했습니다.` : saErrText(e) });
          }
        } else Object.assign(it, { status: 'rolledBack', error: undefined, note: `그사이 누가 관리자를 ${cur || '(없음)'}(으)로 바꿔 두어 그대로 둠` });
      }
    } catch (e) {
      if (statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined, note: '계정이 지워져 있어 되돌릴 것 없음' });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  // 주소: 바꾼 순서의 반대로
  for (const it of todo.filter((x) => x.kind === 'rename').reverse()) {
    try {
      const u = await deps.call<{ userPrincipalName: string; displayName: string; department?: string }>('GET', `/users/${it.userId}?$select=userPrincipalName,displayName,department`);
      const b = it.before || {};
      const a = it.after || {};
      if (lower(u.userPrincipalName) === lower(b.upn)) Object.assign(it, { status: 'rolledBack', error: undefined });
      // 끝까지 안 간 항목인데 앞뒤 어느 주소도 아니면 이번 실행이 바꾼 것이 아님
      else if (lower(u.userPrincipalName) !== lower(a.upn) && it.status !== 'done') Object.assign(it, { status: 'rolledBack', error: undefined, note: `이번에 바꾸지 않음(지금 주소 ${u.userPrincipalName})` });
      else if (lower(u.userPrincipalName) !== lower(a.upn)) Object.assign(it, { status: 'rollbackFailed', error: `그사이 주소가 ${u.userPrincipalName}(으)로 바뀌어 건너뜀` });
      else {
        const body: Record<string, unknown> = { userPrincipalName: b.upn };
        if (b.displayName && u.displayName === a.displayName && a.displayName !== b.displayName) body.displayName = b.displayName;
        // 전에 부서가 비어 있었으면 다시 비운다
        if (a.department && u.department === a.department && a.department !== b.department) body.department = b.department || null;
        await deps.call('PATCH', `/users/${it.userId}`, body);
        try {
          await deps.call('PATCH', `/users/${it.userId}`, { mail: b.mail || b.upn });
        } catch {
          /* 메일은 못 돌려도 주소는 돌아감 */
        }
        Object.assign(it, { status: 'rolledBack', error: undefined });
      }
    } catch (e) {
      // 계정이 지워졌으면 되돌릴 것이 없음(매번 실패로 남지 않게)
      if (statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined, note: '계정이 지워져 있어 되돌릴 것 없음' });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  // 이번 실행이 만든 계정 지우기(이어받은 계정은 지우지 않음)
  for (const it of todo.filter((x) => x.kind === 'create')) {
    let uid = it.userId;
    if (!uid && (it.status === 'todo' || it.status === 'failed')) {
      // 끊긴 실행: 만들었는지 주소로 확인(이번 실행 뒤에 만들어진 것만)
      try {
        const u = await deps.call<{ id: string; createdDateTime?: string }>('GET', `/users/${encodeURIComponent(String(it.after && it.after.upn))}?$select=id,createdDateTime`);
        if (u.createdDateTime && Date.parse(u.createdDateTime) >= Date.parse(run.at) - CLOCK_SKEW_MS) uid = u.id;
      } catch {
        uid = undefined;
      }
    }
    if (!uid) {
      Object.assign(it, { status: 'rolledBack' });
      tick(it.label);
      continue;
    }
    try {
      await deps.call('DELETE', `/users/${uid}`);
      Object.assign(it, { status: 'rolledBack', error: undefined });
    } catch (e) {
      if (statusOf(e) === 404) Object.assign(it, { status: 'rolledBack', error: undefined });
      else Object.assign(it, { status: 'rollbackFailed', error: saErrText(e) });
    }
    tick(it.label);
    await save();
  }
  const failed = run.items.filter((x) => x.status === 'rollbackFailed');
  // 실패가 있으면 다시 되돌릴 수 있게 rolledBackAt을 남기지 않고 실패 항목은 'done'으로(오류 글은 남김)
  if (!failed.length) Object.assign(run, { rolledBackAt: new Date(now()).toISOString(), status: run.status === 'running' ? 'failed' : run.status });
  // 실패한 것은 원래 상태로 돌려 다시 되돌릴 수 있게
  else run.items.forEach((x, i) => x.status === 'rollbackFailed' && Object.assign(x, { status: firstStatus[i] }));
  Object.assign(run, { rollbackStartedAt: undefined });
  await save(true);
  return run;
}

// ---------------- 메일 그룹(배포 목록) 명령 파일 ----------------

const psq = (v: string): string => `'${String(v).replace(/'/g, "''")}'`;

/** 메일 그룹 회원을 바꿀 때 쓸 주소: 주소를 바꾸는 학생은 새 주소(실행 결과에서 실패했으면 옛 주소), 만들기 실패한 계정 표시 */
function exchangeAddrs(plan: ISaPlan, run?: ISaRun): { finalUpn: { [uid: string]: string }; failedCreate: { [upn: string]: boolean } } {
  const finalUpn: { [uid: string]: string } = {};
  plan.students.forEach((s) => {
    if (s.userId && (s.action === 'rename' || s.action === 'keep')) finalUpn[s.userId] = s.toUpn;
  });
  if (run)
    run.items
      .filter((x) => x.kind === 'rename' && x.userId && x.status !== 'done' && x.status !== 'skipped' && x.status !== 'simulated')
      .forEach((x) => {
        if (x.before && x.before.upn) finalUpn[x.userId as string] = x.before.upn;
      });
  const failedCreate: { [upn: string]: boolean } = {};
  if (run) run.items.filter((x) => x.kind === 'create' && x.status === 'failed').forEach((x) => (failedCreate[lower(x.after && x.after.upn)] = true));
  return { finalUpn, failedCreate };
}

/**
 * 메일 그룹 자동 실행기(1.91.0)로 보낼 건: 명령 파일과 같은 주소·같은 건너뜀 규칙.
 * pure(groupId)가 false인 그룹(동기화·동적 그룹 등)은 leftover로 돌려준다(명령 파일로).
 */
export function exchangeOps(plan: ISaPlan, run: ISaRun | undefined, pure: (groupId: string) => boolean): { ops: IMailOp[]; leftover: string[]; skipped: number } {
  const ops: IMailOp[] = [];
  const leftover: string[] = [];
  let skipped = 0;
  const { finalUpn, failedCreate } = exchangeAddrs(plan, run);
  plan.groups
    .filter((g) => g.exchange && g.groupMail && (g.add.length || g.remove.length))
    .forEach((g) => {
      if (!pure(g.groupId)) {
        leftover.push(g.groupName);
        return;
      }
      const gm = g.groupMail as string;
      g.add.forEach((m) => {
        if (failedCreate[lower(m.upn)]) {
          skipped++;
          return;
        }
        ops.push({ g: gm, gName: g.groupName, m: (m.userId && finalUpn[m.userId]) || m.upn, name: m.name, op: 'add' });
      });
      g.remove.forEach((m) => ops.push({ g: gm, gName: g.groupName, m: finalUpn[m.userId] || m.upn, name: m.name, op: 'remove' }));
    });
  return { ops, leftover, skipped };
}

/**
 * 메일 그룹(배포 목록·메일 사용 보안 그룹) 회원 바꾸기 Exchange PowerShell 명령 파일.
 * 앱의 '모두 바꾸기'가 끝난 뒤 실행한다(새 주소·새 계정이 있어야 넣을 수 있음). 실행 결과가 있으면 실제 주소로 적는다.
 * 맨 아래에 되돌리기 명령을 주석으로 넣는다. 비밀번호는 넣지 않는다.
 */
export function exchangeScript(plan: ISaPlan, run?: ISaRun, now: Date = new Date()): string | undefined {
  const ops = plan.groups.filter((g) => g.exchange && g.groupMail && (g.add.length || g.remove.length));
  if (!ops.length) return undefined;
  const { finalUpn, failedCreate } = exchangeAddrs(plan, run);
  const stamp = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
  const L: string[] = [
    `# 학생 반 메일 그룹 회원 바꾸기 (${plan.year}학년도, ${stamp} 만듦)`,
    '# 메일 그룹(배포 목록)은 Microsoft가 웹 앱에서 회원을 바꾸지 못하게 막아 두어, 이 명령 파일로 바꿉니다.',
    "# 1) 앱에서 '모두 바꾸기'를 먼저 끝내고 30분쯤 지나서 실행합니다(바뀐 주소·새 계정이 Exchange에 퍼져야 찾을 수 있음).",
    '#    \'찾을 수 없음(couldn\'t be found)\' 실패가 나오면 조금 더 기다렸다가 같은 파일을 다시 실행합니다.',
    '# 2) Exchange 관리자(또는 전역 관리자) 계정으로 Windows PowerShell을 열고, 처음 한 번만: Install-Module ExchangeOnlineManagement -Scope CurrentUser',
    '# 3) 이 파일을 실행합니다: powershell -ExecutionPolicy Bypass -File "이 파일 경로"  (또는 내용을 복사해 붙여 넣기)',
    '# 같은 파일을 두 번 실행해도 됩니다(이미 넣은·뺀 회원은 건너뜀).',
    '# 되돌리기: 같은 파일을 -Undo 를 붙여 실행합니다(powershell -ExecutionPolicy Bypass -File "이 파일 경로" -Undo).',
    'param([switch]$Undo)',
    '',
    "$ErrorActionPreference = 'Continue'",
    'Connect-ExchangeOnline -ShowBanner:$false',
    '$script:ok = 0; $script:bad = 0; $script:addBad = @{}',
    '# 새 그룹에 넣지 못한 학생은 옛 그룹에서 빼지 않는다(어느 반 그룹에도 없는 일이 없게)',
    'function Add-M($g, $m) {',
    '  try { Add-DistributionGroupMember -Identity $g -Member $m -BypassSecurityGroupManagerCheck -ErrorAction Stop; $script:ok++ }',
    "  catch { if ($_.Exception.Message -match 'already a member') { $script:ok++ } else { $script:bad++; $script:addBad[$m.ToLower()] = $true; Write-Warning \"넣기 실패: $g ← $m : $($_.Exception.Message)\" } }",
    '}',
    'function Remove-M($g, $m) {',
    "  if ($script:addBad.ContainsKey($m.ToLower())) { $script:bad++; Write-Warning \"빼지 않음(새 그룹에 넣지 못함): $g → $m\"; return }",
    '  try { Remove-DistributionGroupMember -Identity $g -Member $m -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop; $script:ok++ }',
    "  catch { if ($_.Exception.Message -match \"isn't a member|is not a member\") { $script:ok++ } else { $script:bad++; Write-Warning \"빼기 실패: $g → $m : $($_.Exception.Message)\" } }",
    '}',
    ''
  ];
  const adds: string[] = [];
  const removes: string[] = [];
  const undoAdds: string[] = [];
  const undoRemoves: string[] = [];
  let skipped = 0;
  ops.forEach((g) => {
    const gm = psq(g.groupMail as string);
    g.add.forEach((m) => {
      if (failedCreate[lower(m.upn)]) {
        skipped++;
        adds.push(`  # (만들기 실패로 건너뜀) ${m.name} ${m.upn}`);
        return;
      }
      const who = psq((m.userId && finalUpn[m.userId]) || m.upn);
      adds.push(`  Add-M ${gm} ${who}  # ${m.name}`);
      undoAdds.push(`  Remove-M ${gm} ${who}  # ${m.name}`);
    });
    g.remove.forEach((m) => {
      const who = psq(finalUpn[m.userId] || m.upn);
      removes.push(`  Remove-M ${gm} ${who}  # ${m.name}`);
      undoRemoves.push(`  Add-M ${gm} ${who}  # ${m.name}`);
    });
  });
  // 넣기 먼저(어느 반 그룹에도 없는 때가 없게), 빼기 나중. 되돌리기(-Undo)는 뺀 것을 다시 넣고 넣은 것을 뺀다
  L.push('if (-not $Undo) {', '  # ---- 넣기', ...adds, '  # ---- 빼기', ...removes, '} else {', '  # ---- 되돌리기: 뺀 회원 다시 넣기', ...undoRemoves, '  # ---- 되돌리기: 넣은 회원 빼기', ...undoAdds, '}', '');
  L.push('Write-Host "끝: 성공 $script:ok, 실패 $script:bad (실패가 있으면 위 경고를 확인해 주세요)"', 'Disconnect-ExchangeOnline -Confirm:$false');
  if (skipped) L.push(`# 만들기에 실패한 계정 ${skipped}개는 넣지 않았습니다.`);
  return L.join('\r\n') + '\r\n';
}

// ---------------- 읽기(미리 보기 재료) ----------------

async function allPages<V>(call: SaCall, path: string): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 100; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await call('GET', next);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  // 말없이 잘리면 학생을 못 찾아 새로 만들 수 있으니 멈춘다
  if (next) throw new Error('학교 계정·그룹이 너무 많아 모두 읽지 못했습니다. 관리자에게 알려 주세요.');
  return out;
}

const DIR_SELECT = 'id,userPrincipalName,displayName,mail,department,givenName,surname,jobTitle,officeLocation,businessPhones,accountEnabled,usageLocation,proxyAddresses,onPremisesSyncEnabled,assignedLicenses,licenseAssignmentStates,createdDateTime';
/** 학생 계정(관리자(매니저)까지)과 관리자 칸을 찾을 학교 계정 전체. 관리자를 못 읽으면 manager는 undefined(관리자 칸은 바꾸지 않음) */
export async function loadDirPeople(call: SaCall): Promise<{ students: IDirStudent[]; people: ISaPerson[] }> {
  const all = await allPages<IDirStudent>(call, `/users?$select=${DIR_SELECT}&$top=999`);
  await loadManagers(call, all);
  return {
    students: all.filter((u) => isStudentUpn(u.userPrincipalName)),
    people: all.filter((u) => !/#EXT#/i.test(u.userPrincipalName)).map((u) => ({ id: u.id, mail: u.mail, userPrincipalName: u.userPrincipalName, displayName: u.displayName, accountEnabled: u.accountEnabled }))
  };
}

/** 학생 계정만(관리자는 읽지 않음, manager = undefined) */
export async function loadDirStudents(call: SaCall): Promise<IDirStudent[]> {
  const all = await allPages<IDirStudent>(call, `/users?$select=${DIR_SELECT}&$top=999`);
  return all.filter((u) => isStudentUpn(u.userPrincipalName));
}

export async function loadClassGroups(call: SaCall): Promise<ISaGroup[]> {
  return (await loadAllGroups(call)).filter((g) => !!classOfGroup(g));
}

/** 학교의 모든 그룹('추가 그룹' 칸을 찾을 때) */
export async function loadAllGroups(call: SaCall): Promise<ISaGroup[]> {
  const sel = 'id,displayName,mail,mailEnabled,securityEnabled,groupTypes,membershipRule,onPremisesSyncEnabled,resourceProvisioningOptions';
  // 그룹이 주는 라이선스도 함께(못 읽으면 빼고 다시 읽음: 라이선스 알림만 빠짐)
  try {
    return await allPages<ISaGroup>(call, `/groups?$select=${sel},assignedLicenses&$top=999`);
  } catch (e) {
    if (!isStatus(e, 400)) throw e;
    return allPages<ISaGroup>(call, `/groups?$select=${sel}&$top=999`);
  }
}

/** 그룹 안 사람(그룹 속 그룹까지)의 계정 id. 양식 받기에서 그룹을 골라 그 사람만 채울 때 */
export async function loadGroupUserIds(call: SaCall, groupId: string): Promise<{ [id: string]: boolean }> {
  const all = await allPages<{ id: string; '@odata.type'?: string }>(call, `/groups/${groupId}/transitiveMembers?$select=id&$top=999`);
  const out: { [id: string]: boolean } = {};
  all.forEach((m) => {
    if (!m['@odata.type'] || m['@odata.type'] === '#microsoft.graph.user') out[m.id] = true;
  });
  return out;
}

export async function loadMembers(call: SaCall, groupIds: string[]): Promise<{ [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] }> {
  const out: { [id: string]: { id: string; userPrincipalName: string; displayName?: string }[] } = {};
  const ids = groupIds.slice();
  await pool(ids, 4, async (id) => {
    out[id] = await allPages(call, `/groups/${id}/members/microsoft.graph.user?$select=id,userPrincipalName,displayName&$top=999`);
  });
  return out;
}

/** 구독(라이선스) 목록. all이면 정지된 구독도(명단에 이름을 적을 때) */
export async function loadSkus(call: SaCall, all?: boolean): Promise<ISaSku[]> {
  const r = await call<{ value: { skuId: string; skuPartNumber: string; consumedUnits: number; prepaidUnits?: { enabled?: number }; capabilityStatus?: string }[] }>('GET', '/subscribedSkus');
  return sortSkus(
    (r.value || [])
      .filter((s) => all || (s.capabilityStatus !== 'Suspended' && s.capabilityStatus !== 'Deleted'))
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
      const real = s.action === 'keep' || s.action === 'rename' || s.action === 'create';
      return [String(s.grade), String(s.cls), String(s.num), s.name, real ? s.toUpn : '', s.fromUpn && s.action === 'rename' ? s.fromUpn : '', label[s.action], it ? res[it.status] : s.action === 'keep' ? '그대로' : '', (it && (it.error || it.note)) || s.why || ''];
    });
}
export const RESULT_HEADERS = ['학년', '반', '번호', '이름', '새 MS 계정', '이전 MS 계정', '할 일', '결과', '메모'];

// ---------------- 지금 학생 계정 명단(지급 명단) 받기 ----------------

export const ACCOUNT_LIST_HEADERS = ['학년', '반', '번호', '학번', '이름', 'MS 계정(로그인 주소)', '기본 메일', '반 그룹', '부서', '라이선스', '로그인', '만든 날', '확인할 점'];

/**
 * 지금 Microsoft 365에 있는 학생 계정(학번 모양 주소) 한 줄씩. 비밀번호는 없다(읽을 수도 없음).
 * 학년·반·번호는 주소의 학번(5자리)에서, 반 그룹은 '1학년 1반' 모양 그룹 회원에서 읽는다.
 */
export function accountListRows(
  dir: IDirStudent[],
  groups: ISaGroup[],
  members: { [groupId: string]: { id: string }[] },
  skus: Pick<ISaSku, 'skuId' | 'skuPartNumber'>[],
  domain?: string
): string[][] {
  return accountList(dir, groups, members, skus, domain).rows;
}

export interface IAccountList {
  /** '전체' 시트 줄(ACCOUNT_LIST_HEADERS) */
  rows: string[][];
  /** 반별 지급 명단: 시트 이름 → 줄(HAND_OUT_HEADERS) */
  sheets: { name: string; rows: string[][] }[];
  /** 반별 시트에서 뺀 계정 수(로그인 막힘·학번 모양 아님·학년도 없는 주소) */
  excluded: number;
  /** 주소 앞 두 자리가 여럿(전환 중)이면 그 목록 */
  prefixes: string[];
  /** '학생 명단(올리기 양식)' 시트 줄(UPLOAD_HEADERS). 지금 학년도 주소(가장 많은 앞자리)의 학번 모양 계정만 */
  upload: string[][];
  /** 주소 학년도(앞자리)가 달라 올리기 양식에서 뺀 계정 수(지난 학년도 졸업생·이미 바꾼 계정 등) */
  uploadOtherYear: number;
  /** 올리기 양식에서 그룹으로만 받은 라이선스가 있어 참고 칸에 적은 학생 수 */
  uploadGroupLic?: number;
  /** 올리기 양식에 넣은 학년도 앞자리('' = 앞자리 없는 학교) */
  uploadPrefix: string;
}

/**
 * '2. 고쳐서 올리기' 양식 머리글(빈 양식·지금 명단 받기 공통).
 * 학년·반·번호는 새 학년도 값을 적는 칸(학번은 앱이 만듦: 학번 열을 두면 학년·반·번호와 따로 고쳐 어긋나기 쉬움).
 * 지난 학번·지난 계정은 재학생의 지금 계정을 정확히 찾는 칸. 마지막 열은 앱이 읽지 않는 참고 칸.
 */
/** 1.94: '이름' 칸 없이 성·이름(성 빼고)·표시 이름으로(학생 이름은 앱이 이 칸들로 만듦), '새 계정' 칸으로 주소를 정함 */
export const UPLOAD_HEADERS = ['학년', '반', '번호', '성', '이름(성 빼고)', '표시 이름', '새 계정', '지난 학번', '지난 계정', '반 그룹', '추가 그룹', '라이선스', '직함', '부서', '사무실', '사무실 전화', '관리자(매니저)', '참고(앱이 읽지 않음)'];
/** 비워도 되는 바꾸기 칸(반 그룹·추가 그룹·라이선스·계정 정보) */
export const UPLOAD_OPTIONAL = ['성', '이름(성 빼고)', '표시 이름', '새 계정', '반 그룹', '추가 그룹', '라이선스', '직함', '부서', '사무실', '사무실 전화', '관리자(매니저)'];
/** 올리기 양식에서 새 학년도 값을 적는 열 수(앞에서부터: 학년·반·번호) */
export const UPLOAD_NEW_COLS = 3;
/** 그룹을 골라 받은 일부 학생 양식의 시트 이름(올리면 '일부 학생 명단'으로 읽음) */
export const UPLOAD_SHEET_PART = '학생 명단(올리기 양식, 일부)';
export const UPLOAD_SHEET = '학생 명단(올리기 양식)';
export const UPLOAD_HELP = [
  '한 줄에 학생 한 명씩, 새 학년도(바꾼 뒤) 학년·반·번호와 성·이름(성 빼고)·표시 이름을 적습니다. 학년·반·번호는 숫자만 적습니다. 학번(예: 20305)은 앱이 학년·반·번호로 만듭니다.',
  "학생 이름: 따로 '이름' 칸은 없습니다. 성·이름(성 빼고)이 한글이면 성+이름으로, 아니면 표시 이름에서 학번·[ ]·( ) 안 글자를 뺀 이름으로 학생을 알아봅니다. 새 학생은 성·이름(성 빼고)이나 표시 이름 중 하나는 꼭 적습니다.",
  "'새 계정': 바꾼 뒤 이 학생이 쓸 로그인 주소입니다(예: 27_20305@학교 도메인, 아이디만 적으면 학교 도메인을 붙임). 비우면 앱이 새 학년도 앞자리와 학번으로 정합니다(예: 27_20305).",
  "받은 양식의 '새 계정'에는 지금 주소가 들어 있어, 그대로 두면 주소를 바꾸지 않습니다(반 그룹·표시 이름 속 학년·반·번호는 새 반으로 바꿈).",
  "'새 계정'은 숫자 학번 모양(27_20305 또는 20305)만 됩니다. 앱이 이 모양으로 학생 계정을 알아보기 때문입니다. 학번이 새 학년·반·번호와 다르면 미리 보기에 알림이 나오고, 지금 다른 학생이 쓰는 주소는 줄 수 없습니다.",
  "회색 칸(지난 학번·지난 계정)은 지금 계정을 찾는 칸이라 고치지 않습니다.",
  "재학생: '지난 학번'(지금 학번, 예: 10305)이나 '지난 계정'(지금 로그인 주소)을 꼭 남겨 둡니다. 이 칸으로 지금 계정을 정확히 찾아 주소만 바꿉니다(메일·파일은 그대로).",
  "신입생·전입생: 맨 아래에 줄을 더해 학년·반·번호·이름만 적고 '지난 학번'·'지난 계정'은 비워 둡니다. 새 계정을 만듭니다.",
  "'지금 학생 명단을 채운 양식'으로 받은 파일은 지금 학생이 미리 채워져 있습니다. 학년·반·번호 칸을 새 반 편성대로 채우고(주소도 바꾸려면 '새 계정' 칸도), 졸업생·전출생 줄은 지웁니다. 그룹을 골라 받은 양식(시트 이름에 '일부')은 일부 학생 명단으로 읽어, 명단에 없는 학생은 반 그룹에서 빼지 않습니다. 학년·반·번호가 빈 줄이 있으면 올릴 때 막힙니다.",
  "'반 그룹': 비워 두면 새 반의 반 그룹(예: 1학년 10반 → 110@ 메일 그룹)에 넣고 옛 반 그룹에서 뺍니다. 다른 그룹에 넣을 학생만 그 그룹 메일 주소(예: 110@학교 도메인 또는 110)를 적습니다.",
  "'추가 그룹': 반 그룹 말고 더 넣을 그룹(동아리·학년 전체·방과후 등)을 적습니다. 여럿이면 쉼표(,)로 나눕니다(예: grade1@daejin.sen.hs.kr, 과학동아리). 그룹 메일 주소나 정확한 그룹 이름으로 적고(이름에 쉼표가 있으면 메일 주소로), 적은 그룹에 넣기만 합니다(다른 회원은 빼지 않음). 메일 그룹은 반 그룹 모양이거나 관리 › 실행기 자동 작업에서 허용한 그룹이면 자동 실행기로, 아니면 명령 파일로 넣습니다.",
  "'성'·'이름(성 빼고)'·'표시 이름'·'직함'·'부서'·'사무실'·'사무실 전화': 학생 계정의 정보를 바꿉니다. 비워 두면 그대로 둡니다(표시 이름은 화면의 이름 형식, 부서는 '1학년 3반', 직함은 새 계정이면 '학생'). 적은 칸만 바꾸고, 적은 값이 앱이 정하는 값보다 먼저입니다. 칸을 지우려면 '-'를 적습니다(표시 이름은 지울 수 없고, 새 계정·주소 바꾸는 학생의 부서·새 계정의 직함은 '-'면 앱이 정하는 값). 새 계정은 성·이름을 비우면 명단 이름으로 나눠 채웁니다(남궁·황보 같은 두 글자 성은 목록대로, 그 밖의 4글자 이름은 비움). 표시 이름에는 학생 이름이 그대로 들어가야 합니다(예: 김민준, 20305 김민준, [1학년 1반 1번]김민준). 받은 양식에는 부서 말고는 지금 값이 채워져 있습니다. 반이 바뀐 학생의 표시 이름·성을 그대로 두면 그 안의 학번과 'N학년 N반 N번'을 앱이 새 값으로 고치고, 부서가 'N학년 N반' 모양이면 새 반으로 바꿉니다(미리 보기에서 확인). 수식(=…)은 값으로 붙여넣기 합니다.",
  "'관리자(매니저)': 그 학생의 매니저(담임 선생님)의 학교 메일을 적습니다(Teams·Outlook 조직도에 보임, 앱 관리자나 Microsoft 365 관리자 역할과는 다름). 한 반 학생에게는 같은 담임 메일을 적습니다(한 칸에 적고 아래로 끌어 채우기). 선생님 메일은 선생님 계정 양식의 '메일' 칸에서 볼 수 있습니다. 비워 두면 그대로 두고, '-' 하나만 적으면 매니저를 지웁니다. 새 계정은 만든 뒤 정합니다. 학생·로그인이 막힌 계정은 매니저로 정할 수 없습니다. 받은 양식에는 지금 매니저가 채워져 있습니다(읽지 못했으면 비어 있고, 그대로 올리면 바뀌지 않음).",
  "'라이선스': 비워 두면 지금 라이선스를 그대로 둡니다(새 계정은 화면에서 고른 라이선스). 적으면 적은 라이선스만 남깁니다(여럿이면 쉼표로 나눔, 예: Office 365 A1 (학생)). '없음'이라고 적으면 직접 받은 라이선스를 모두 회수합니다. 그룹으로 받은 라이선스는 이 칸에 채우지 않고 '참고' 칸에 보이며, 앱이 넣거나 빼지 않습니다(라이선스를 주는 그룹에서 관리).",
  "'참고(앱이 읽지 않음)' 칸은 지금 반·지금 그룹·확인할 점을 적어 둔 칸입니다. 고치거나 지워도 됩니다.",
  '머리글(색칠된 첫 줄) 이름은 바꾸거나 지우지 않습니다. 다른 파일에서 복사할 때는 값으로 붙여넣기(붙여넣기 › 값만 붙여넣기) 합니다.',
  '이 파일에는 학생 개인정보(이름·계정)가 들어갑니다. 올린 뒤에는 내 컴퓨터의 파일을 지우고, 메신저·메일로 주고받지 않습니다.'
];
export const HAND_OUT_HEADERS = ['번호', '학번', '이름', 'MS 계정(로그인 주소)', '처음 비밀번호(따로 안내)', '받은 확인', '비고'];

/** 명단 + 반별 지급 명단. domain이 있으면 그 도메인 계정만(교육청 공용 테넌트 대비) */
export function accountList(
  dirAll: IDirStudent[],
  groups: ISaGroup[],
  members: { [groupId: string]: { id: string }[] },
  skus: Pick<ISaSku, 'skuId' | 'skuPartNumber'>[],
  domain?: string
): IAccountList {
  const dom = lower(domain);
  const dir = dom ? dirAll.filter((u) => lower(u.userPrincipalName).endsWith(`@${dom}`)) : dirAll;
  const groupsOf: { [uid: string]: ISaGroup[] } = {};
  groups.forEach((g) =>
    (members[g.id] || []).forEach((m) => {
      (groupsOf[m.id] = groupsOf[m.id] || []).push(g);
    })
  );
  const skuOf: { [id: string]: string } = {};
  skus.forEach((k) => (skuOf[lower(k.skuId)] = skuName(k)));
  const students = dir.filter((u) => isStudentUpn(u.userPrincipalName));
  /** 주소 앞 두 자리(26_)가 가장 많은 것 = 지금 학년도 */
  const prefixOf = (u: IDirStudent): string => {
    const m = /^(\d{2})_/.exec(lower(u.userPrincipalName));
    return m ? m[1] : '';
  };
  const count: { [p: string]: number } = {};
  students.forEach((u) => (count[prefixOf(u)] = (count[prefixOf(u)] || 0) + 1));
  const main = Object.keys(count)
    .filter((k) => k)
    .sort((a, b) => count[b] - count[a] || (a < b ? 1 : -1))[0];
  const rows = students
    .map((u) => {
      const addrId = idOfUpn(u.userPrincipalName) || '';
      const five = /^\d{5}$/.test(addrId);
      // 표시 이름에 'N학년 N반 N번'이 있으면 그것이 지금 반(주소를 그대로 둔 학교는 주소 속 학번이 옛 반일 수 있음)
      const dk = /(\d)\s*학년\s*(\d{1,2})\s*반\s*(\d{1,2})\s*번/.exec(String(u.displayName || ''));
      const g = dk ? Number(dk[1]) : five ? Number(addrId[0]) : 0;
      const c = dk ? Number(dk[2]) : five ? Number(addrId.slice(1, 3)) : 0;
      const n = dk ? Number(dk[3]) : five ? Number(addrId.slice(3)) : 0;
      const id = dk ? `${g}${String(c).padStart(2, '0')}${String(n).padStart(2, '0')}` : addrId;
      // 배포 목록은 같은 반의 다른 그룹(보안·Microsoft 365)이 있으면 빼고(학부모 안내 메일 그룹 등), 그 반 그룹이 배포 목록뿐이면(110@ 같은 반 메일 그룹) 넣는다
      const isDl = (x: ISaGroup): boolean => !!x.mailEnabled && !x.securityEnabled && (x.groupTypes || []).indexOf('Unified') < 0;
      const mine = groupsOf[u.id] || [];
      const keyOf = (x: ISaGroup): string => {
        const k = classOfGroup(x);
        return k ? `${k.grade}-${k.cls}` : x.id;
      };
      const gs = mine
        .filter((x) => !isDl(x) || !mine.some((y) => !isDl(y) && keyOf(y) === keyOf(x)))
        .slice()
        .sort((a, b) => (a.displayName < b.displayName ? -1 : 1));
      // 라이선스 이름을 못 읽었으면(구독 목록 권한 없음) 개수만
      const owned = u.assignedLicenses || [];
      // 그룹으로만 받은 라이선스(앱이 학생에게서 빼거나 넣지 않음): 올리기 양식에서는 라이선스 칸이 아니라 참고 칸에, '계정 자세히' 시트에는 '(그룹)'을 붙여
      const viaGroupOnly = (x: string): boolean => licViaGroupOnly(u, x);
      const nameOf = (x: string): string => skuOf[lower(x)] || `(이름 모름 ${x.slice(0, 8)})`;
      const lic = !skus.length ? (owned.length ? [`있음 ${owned.length}개`] : []) : owned.map((l) => `${nameOf(l.skuId)}${viaGroupOnly(l.skuId) ? '(그룹)' : ''}`);
      const licDirect = owned.filter((l) => !viaGroupOnly(l.skuId)).map((l) => nameOf(l.skuId));
      const licGroup = owned.filter((l) => viaGroupOnly(l.skuId)).map((l) => nameOf(l.skuId));
      // 학번 뒤 이름만(표시 이름이 '10101 김하나'·'26_10101'이어도)
      const name = String(u.displayName || '')
        .replace(/(\d{2}_)?\d+/g, (m: string) => (/^(\d{2}_)?\d{5}$/.test(m) ? '' : m))
        .trim();
      const notes: string[] = [];
      if (!gs.length) notes.push('반 그룹 없음');
      // 같은 반 그룹이 둘(보안 그룹 + 학부모 메일 그룹 등)인 것은 괜찮고, 서로 다른 반에 들어 있으면 알림
      const classes = new Set(gs.map(keyOf));
      if (classes.size > 1) notes.push('여러 반 그룹에 들어 있음');
      if (five && gs.length && !gs.some((x) => {
        const k = classOfGroup(x);
        return !!k && k.grade === g && k.cls === c;
      }))
        notes.push('학번 반과 그룹 반이 다름');
      if (!lic.length) notes.push('라이선스 없음');
      if (u.accountEnabled === false) notes.push('로그인 막힘');
      if (u.onPremisesSyncEnabled) notes.push('학교 서버 동기화 계정');
      const pre = prefixOf(u);
      if (main && pre && pre !== main) notes.push(pre < main ? `지난 학년도 주소(${pre}_, 졸업·전출?)` : `다음 학년도 주소(${pre}_)`);
      if (main && !pre) notes.push('학년도 없는 주소');
      if (!five) notes.push('학번이 5자리가 아님');
      // 올리기 양식에는 로그인 막힌 학생(휴학 등)도 넣는다(빠지면 복학 때 새 계정을 또 만들 수 있음). 지급 명단에는 뺀다
      const usable = (five || !!dk) && g >= 1 && g <= 3 && c >= 1 && n >= 1;
      const handOut = usable && !!pre && u.accountEnabled !== false;
      return {
        pre,
        g,
        c,
        handOut,
        usable,
        inClass: gs.length > 0,
        licKnown: !!skus.length && licDirect.every((x) => x.indexOf('(이름 모름') !== 0),
        licDirect,
        licGroup: skus.length ? licGroup : [],
        prof: profileOfDir(u),
        mgr: personMail(u.manager),
        disp: String(u.displayName || '').trim(),
        mismatch: notes.indexOf('학번 반과 그룹 반이 다름') >= 0,
        // 지금 학년도 주소 먼저, 그다음 학번 순
        key: [prefixOf(u) === main ? 0 : 1, g || 9, c || 99, n || 99, id, lower(u.userPrincipalName)],
        row: [
          g ? String(g) : '',
          c ? String(c) : '',
          n ? String(n) : '',
          id,
          name || u.displayName || '',
          u.userPrincipalName,
          u.mail || '',
          gs.map((x) => (x.mail && x.displayName.indexOf(x.mail) < 0 ? `${x.displayName} (${x.mail})` : x.displayName)).join(', '),
          u.department || '',
          lic.join(', '),
          u.accountEnabled === false ? '막힘' : '사용',
          u.createdDateTime ? u.createdDateTime.slice(0, 10) : '',
          notes.join(', ')
        ]
      };
    });
  rows.sort((a, b) => {
    for (let i = 0; i < a.key.length; i++) {
      const x = a.key[i];
      const y = b.key[i];
      if (x !== y) return typeof x === 'number' && typeof y === 'number' ? x - y : String(x) < String(y) ? -1 : 1;
    }
    return 0;
  });
  // 반별 지급 명단: 주소 학년도(26_·27_)마다. 학년도가 둘 이상(전환 중)이면 시트 이름 앞에 붙인다
  const pres = Object.keys(count)
    .filter((k) => k)
    .sort((a, b) => (a < b ? 1 : -1));
  const many = pres.length > 1;
  const sheets: { name: string; rows: string[][] }[] = [];
  pres.forEach((pre) => {
    const mine = rows.filter((r) => r.handOut && r.pre === pre);
    Array.from(new Set(mine.map((r) => `${r.g}-${r.c}`))).forEach((k) =>
      sheets.push({
        name: many ? `${pre}_${k}` : k,
        rows: mine.filter((r) => `${r.g}-${r.c}` === k).map((r) => [r.row[2], r.row[3], r.row[4], r.row[5], '', '', r.mismatch ? '반 그룹 확인' : ''])
      })
    );
  });
  // 올리기 양식: 지금 학년도 주소(앞자리가 없는 학교는 전부)·로그인되는 학번 모양 계정. 새 학년도 학년·반·번호는 비워 둔다(그대로 올려 잘못 바뀌지 않게)
  const uploadSrc = rows.filter((r) => r.usable && ((main ? r.pre === main : !r.pre) || r.inClass));
  const upload = uploadSrc
    .map((r) => {
      const [g, c, n, id, , upn] = r.row;
      const rest = r.row[12].split(', ').filter((x) => x && x !== '로그인 막힘');
      const note = [r.licGroup.length ? `그룹으로 받은 라이선스(앱이 바꾸지 않음): ${r.licGroup.join(', ')}` : '', `지금 ${g}학년 ${c}반 ${n}번`, r.row[7] ? `지금 그룹 ${r.row[7]}` : '', g === '3' ? '졸업이면 이 줄 지우기' : '', r.row[10] === '막힘' ? '휴학 등으로 로그인 막힘: 다니지 않으면 이 줄 지우기' : '', ...rest].filter((x) => x).join(', ');
      // 라이선스는 이름을 모두 알 때만 지금 값으로 채운다(그대로 두면 바뀌지 않음). 반 그룹은 비워 새 반 그룹으로
      // 계정 정보는 성·이름·직함·사무실·사무실 전화만 지금 값으로(표시 이름·부서는 옛 학번·옛 반이 남지 않게 비움)
      const p = r.prof;
      // 표시 이름·새 계정은 지금 값(그대로 두면 바뀌지 않음, 주소 바꾸는 학생의 옛 표시 이름은 새 학번으로 앱이 고침)
      return ['', '', '', p.surname, p.givenName, r.disp, upn, id, upn, '', '', r.licKnown ? r.licDirect.join(', ') : '', p.jobTitle, '', p.officeLocation, p.businessPhones, r.mgr, note];
    });
  const uploadOtherYear = rows.filter((r) => r.usable && !r.inClass && !(main ? r.pre === main : !r.pre)).length;
  return { rows: rows.map((r) => r.row), sheets, excluded: rows.filter((r) => !r.handOut).length, prefixes: many ? pres : [], upload, uploadOtherYear, uploadPrefix: main || '', uploadGroupLic: uploadSrc.filter((r) => r.licGroup.length > 0).length };
}
