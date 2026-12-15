import { friendlyError, silentScopes } from './graph';
import { consentError } from './accountSync';
import { NEW_DOMAIN_HEADER } from './graphRunner';
import { IMailOp, RESERVED_ALIASES, isRunnerGroup } from './exoRunner';
import { checkPassword } from './classPassword';
import { ISaGroup, ISaSku, groupProblem, groupViaExchange, isStudentUpn, isTeamGroup, skuName, sortSkus } from './studentAccounts';

/**
 * ⚙️ 관리 › 🧰 M365 간편 관리센터(1.86.0)
 * 계정 1~n개를 골라(검색·그룹 회원 단위) 한 번에 바꾼다:
 *   그룹 넣기/빼기, 라이선스 주기/회수, 연락처(부서·직책·내선·휴대전화·사무실), 관리자(상사), 비밀번호 초기화, 로그인 막기/풀기, 계정 삭제
 * 그리고 계정 만들기·그룹 만들기.
 * 흐름: 대상 고르기 → 할 일 고르기 → 미리 보기(사람마다 지금 값 → 바뀔 값, 그대로·막힘 이유) → 확인 → 실행 → 기록·되돌리기.
 * 권한은 실행 때만 받는다(CENTER_SCOPES). 테스트 주소에서는 아무것도 바꾸지 않고 '시험'으로만 기록한다.
 * 비밀번호는 기록에 남기지 않는다(실행 결과 화면에서 한 번만 보여 줌).
 */

const S = (x: string): string => `https://graph.microsoft.com/${x}`;
/** 실행 때만 동의받는 권한 */
export const CENTER_SCOPES = [
  S('User.ReadWrite.All'),
  S('GroupMember.ReadWrite.All'),
  S('Group.ReadWrite.All'),
  S('LicenseAssignment.ReadWrite.All'),
  S('User-PasswordProfile.ReadWrite.All'),
  S('RoleManagement.Read.Directory')
];
/** 바꾸는 중에는 동의 창 없이만(창이 여러 개 뜨지 않게) */
const W = silentScopes(CENTER_SCOPES);
export const CENTER_HISTORY_FILE = '간편 관리센터 기록.json';
export const CENTER_LOCK_MS = 30 * 60 * 1000;
/** 계정 삭제 한 번에 최대 개수 */
export const CENTER_MAX_DELETE = 100;
export const CENTER_KEEP = 20;
export const CENTER_KEEP_TEST = 5;
/** 한 번에 고를 수 있는 계정 수 */
export const CENTER_MAX_TARGETS = 500;
/** 계정·그룹 이름 등 글자 수 상한(Graph 제한) */
export const CONTACT_MAX: Record<ContactField, number> = { department: 64, jobTitle: 128, businessPhones: 64, mobilePhone: 64, officeLocation: 128 };

export type CenterCall = <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]) => Promise<T>;

// ---------------------------------------------------------------- 모양

export interface ICUser {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
  department?: string | null;
  jobTitle?: string | null;
  businessPhones?: string[];
  mobilePhone?: string | null;
  officeLocation?: string | null;
  accountEnabled?: boolean;
  onPremisesSyncEnabled?: boolean | null;
  userType?: string | null;
  usageLocation?: string | null;
  assignedLicenses?: { skuId: string; disabledPlans?: string[] }[];
  /** 라이선스를 어디서 받았는지(assignedByGroup이 있으면 그룹으로 받음) */
  licenseAssignmentStates?: { skuId: string; assignedByGroup?: string | null; state?: string; disabledPlans?: string[] }[];
  proxyAddresses?: string[];
  createdDateTime?: string;
}
export const CUSER_SELECT =
  'id,displayName,userPrincipalName,mail,department,jobTitle,businessPhones,mobilePhone,officeLocation,accountEnabled,onPremisesSyncEnabled,userType,usageLocation,assignedLicenses,licenseAssignmentStates,proxyAddresses,createdDateTime';

export interface ICGroup extends ISaGroup {
  description?: string | null;
  visibility?: string | null;
  /** 관리자 역할을 줄 수 있는 그룹(권한 있는 역할 관리자만 회원을 바꿈) */
  isAssignableToRole?: boolean | null;
  /** 그룹 기반 라이선스(이 그룹 회원이면 받는 라이선스) */
  assignedLicenses?: { skuId: string }[] | null;
}
export const CGROUP_SELECT =
  'id,displayName,mail,mailEnabled,securityEnabled,groupTypes,membershipRule,onPremisesSyncEnabled,resourceProvisioningOptions,description,visibility,isAssignableToRole,assignedLicenses';

export type ContactField = 'department' | 'jobTitle' | 'businessPhones' | 'mobilePhone' | 'officeLocation';
export const CONTACT_FIELDS: ContactField[] = ['department', 'jobTitle', 'businessPhones', 'mobilePhone', 'officeLocation'];
export const CONTACT_LABEL: Record<ContactField, string> = { department: '부서', jobTitle: '직책', businessPhones: '내선(회사 전화)', mobilePhone: '휴대전화', officeLocation: '사무실' };
export type ContactValues = Record<ContactField, string>;

export interface IPersonRef {
  id: string;
  name: string;
}

/** 할 일(여러 가지를 함께 고를 수 있음. 삭제는 혼자만) */
export interface ICTasks {
  groupAdd: string[];
  groupRemove: string[];
  licAdd: string[];
  licRemove: string[];
  /** 바꿀 칸만. 빈 글자 = 지우기 */
  contact?: Partial<ContactValues>;
  /** undefined = 그대로, null = 지우기 */
  manager?: IPersonRef | null;
  password?: { mode: 'random' | 'same'; same?: string; force: boolean };
  signIn?: 'block' | 'allow';
  /** 로그인 막을 때 이미 로그인된 기기도 로그아웃 */
  revoke?: boolean;
  del?: boolean;
}
export const emptyTasks = (): ICTasks => ({ groupAdd: [], groupRemove: [], licAdd: [], licRemove: [] });

export type CStepKind = 'usage' | 'licAdd' | 'licRemove' | 'groupAdd' | 'groupRemove' | 'contact' | 'manager' | 'signIn' | 'password' | 'delete' | 'createUser' | 'createGroup' | 'deleteGroup';
export type CStepState = 'do' | 'same' | 'blocked';
export type CResult = 'ok' | 'fail' | 'simulated';
export type CUndo = 'ok' | 'fail' | 'skipped' | 'none' | 'simulated';

export interface ICStep {
  kind: CStepKind;
  /** 그룹 id·라이선스 skuId */
  ref?: string;
  /** 사람이 읽는 할 일(그룹 넣기 · 1학년 1반) */
  label: string;
  /** 보여 줄 지금 값 → 바뀔 값 */
  before?: string;
  after?: string;
  state: CStepState;
  /** 막힌 이유·그대로인 이유 */
  note?: string;
  /** 하기는 하지만 알아 둘 점 */
  warn?: string;
  /** 메일 그룹처럼 앱에서 못 하는 일을 대신할 PowerShell 명령 */
  script?: string;
  // 되돌리기용
  contactBefore?: Partial<ContactValues>;
  contactAfter?: Partial<ContactValues>;
  phonesBefore?: string[];
  managerBefore?: IPersonRef | null;
  managerAfter?: IPersonRef | null;
  enabledBefore?: boolean;
  enabledAfter?: boolean;
  disabledPlans?: string[];
  usageBefore?: string | null;
}

export interface ICRow {
  user: ICUser;
  /** 학생·동기화·관리자 역할·나 같은 꼬리표 */
  tags: string[];
  steps: ICStep[];
}

export interface ICPlan {
  rows: ICRow[];
  /** 할 일 자체의 문제(이게 있으면 실행하지 않음) */
  errors: string[];
  warnings: string[];
}

export interface ICContext {
  me: { id: string };
  groups: { [id: string]: ICGroup };
  /** 고른 그룹의 지금 회원(user id) */
  members: { [groupId: string]: string[] };
  /** 고른 그룹의 소유자(user id) */
  owners?: { [groupId: string]: string[] };
  skus: ISaSku[];
  /** 관리자(상사) 지금 값. 할 일에 관리자가 있을 때만 */
  managers?: { [userId: string]: IPersonRef | null };
  /** 관리자 역할 이름(userId → 역할). undefined면 아직 모름(실행 때 다시 확인) */
  roles?: { [userId: string]: string[] };
  usageLocation?: string;
}

// ---------------------------------------------------------------- 꼬리표·보호

const lower = (s?: string | null): string => String(s || '').trim().toLowerCase();
export const isGuest = (u: ICUser): boolean => lower(u.userType) === 'guest' || /#ext#/i.test(u.userPrincipalName);
export const isStudent = (u: ICUser): boolean => isStudentUpn(u.userPrincipalName);
export const isSynced = (u: ICUser): boolean => !!u.onPremisesSyncEnabled;

export function userTags(u: ICUser, ctx: Pick<ICContext, 'me' | 'roles'>): string[] {
  const t: string[] = [];
  if (u.id === ctx.me.id) t.push('나');
  if (isStudent(u)) t.push('학생');
  if (isGuest(u)) t.push('게스트');
  if (isSynced(u)) t.push('학교 서버 동기화');
  if (u.accountEnabled === false) t.push('로그인 막힘');
  const r = ctx.roles && ctx.roles[u.id];
  if (r && r.length) t.push(`관리자 역할(${r.join(', ')})`);
  return t;
}

/** 지금 연락처 값(빈 값은 '') */
export function contactOf(u: ICUser): ContactValues {
  return {
    department: String(u.department || ''),
    jobTitle: String(u.jobTitle || ''),
    businessPhones: (u.businessPhones || [])[0] || '',
    mobilePhone: String(u.mobilePhone || ''),
    officeLocation: String(u.officeLocation || '')
  };
}

export function contactBody(v: Partial<ContactValues>, phonesBefore?: string[]): Record<string, unknown> {
  const b: Record<string, unknown> = {};
  (Object.keys(v) as ContactField[]).forEach((f) => {
    const x = String(v[f] || '').trim();
    if (f === 'businessPhones') b.businessPhones = x ? (phonesBefore && phonesBefore.length > 1 && phonesBefore[0] === x ? phonesBefore : [x]) : [];
    else b[f] = x || null;
  });
  return b;
}

/** 그룹 회원을 앱에서 못 바꾸는 이유(없으면 undefined) */
export function groupBlockReason(g: ICGroup | undefined): string | undefined {
  if (!g) return '그룹을 찾지 못했습니다(그사이 지워졌을 수 있음).';
  if (g.isAssignableToRole) return `'${g.displayName}'은 관리자 역할을 줄 수 있는 그룹이라 앱에서 회원을 바꾸지 않습니다. Microsoft Entra 관리 센터에서 바꿔 주세요.`;
  const p = groupProblem(g);
  if (p) return p;
  // 배포 목록·메일 사용 보안 그룹은 Graph로 회원을 바꿀 수 없다(학생 계정 화면은 명령 파일로 따로 처리)
  if (groupViaExchange(g)) return `'${g.displayName}'은 메일 그룹이라 Microsoft 365가 앱에서 회원을 바꾸지 못하게 합니다. Exchange 관리 센터 › 받는 사람 › 그룹에서 바꿔 주세요.`;
  return undefined;
}

/**
 * 이 라이선스를 주는 그룹(그룹 기반 라이선스) 가운데 앱이 회원을 넣을 수 있는 그룹(2.3.4).
 * 학생 계정을 만들 때 '더 넣을 그룹'에 미리 골라 둔다. 메일 그룹은 만든 뒤 메일 그룹 실행기(또는 명령)로 넣는다.
 */
export function licenseGroupsFor(groups: ICGroup[], skuId: string): ICGroup[] {
  if (!skuId) return [];
  // 메일 그룹도 고른다(만든 뒤 메일 그룹 실행기·명령으로 넣음). 동적 그룹·관리자 역할 그룹은 앱에서 넣지 않는다
  return groups.filter((g) => (g.assignedLicenses || []).some((l) => l.skuId === skuId) && !g.membershipRule && (isMailOnlyGroup(g) || !groupBlockReason(g)));
}

/** 메일 그룹(배포 목록·메일 사용 보안 그룹)인지: Exchange에서만 회원을 바꿀 수 있다 */
export function isMailOnlyGroup(g: ICGroup): boolean {
  const types = g.groupTypes || [];
  if (types.indexOf('Unified') >= 0 || types.indexOf('DynamicMembership') >= 0 || g.membershipRule || g.onPremisesSyncEnabled) return false;
  return !!g.mailEnabled;
}

/**
 * PowerShell 작은따옴표 글자. PowerShell은 굽은 따옴표(‘ ’ ‚ ‛)도 작은따옴표로 보므로 모두 두 번 써서 글자로 남긴다
 * (그대로 두면 그룹 이름·설명의 굽은 따옴표가 문자열을 끝내 명령이 섞인다). 줄바꿈도 명령을 나누므로 빈칸으로
 */
export const psq = (s: string): string => `'${String(s || '').replace(/[\r\n]+/g, ' ').replace(/['\u2018\u2019\u201A\u201B]/g, (c) => c + c)}'`;
/** 메일 그룹 회원 바꾸기 PowerShell 명령(Exchange Online) */
export function exchangeMemberScript(g: ICGroup, upns: string[], add: boolean): string {
  const id = psq(g.mail || g.displayName);
  const verb = add ? 'Add-DistributionGroupMember' : 'Remove-DistributionGroupMember';
  // 그룹 소유자가 아니어도(Exchange 관리자면) 바꿀 수 있게 -BypassSecurityGroupManagerCheck
  const lines = ['Connect-ExchangeOnline'].concat(upns.map((u) => `${verb} -Identity ${id} -Member ${psq(u)} -BypassSecurityGroupManagerCheck${add ? '' : ' -Confirm:$false'}`));
  return lines.join('\n');
}

/** (2.3.5) 만든 계정 하나와 그 계정을 넣을 메일 그룹들 */
export interface IMailAfterItem {
  upn: string;
  name: string;
  groups: ICGroup[];
}

/** 만든 계정 → 메일 그룹 넣기 건(실행기가 맡을 수 있는 모양만) */
export function mailAfterOps(items: IMailAfterItem[]): IMailOp[] {
  const out: IMailOp[] = [];
  items.forEach((it) =>
    it.groups.forEach((g) => {
      if (!g.mail || !isRunnerGroup(g)) return;
      if (out.some((o) => o.g.toLowerCase() === String(g.mail).toLowerCase() && o.m === it.upn.toLowerCase())) return;
      out.push({ g: String(g.mail), m: it.upn.toLowerCase(), op: 'add', name: it.name, gName: g.displayName });
    })
  );
  return out;
}

/** 실행기를 못 쓸 때 보여 줄 Exchange 명령(그룹마다 한 덩어리) */
export function mailAfterScript(items: IMailAfterItem[]): string {
  const byGroup: { [id: string]: { g: ICGroup; upns: string[] } } = {};
  const order: string[] = [];
  items.forEach((it) =>
    it.groups.forEach((g) => {
      if (!byGroup[g.id]) {
        byGroup[g.id] = { g, upns: [] };
        order.push(g.id);
      }
      if (byGroup[g.id].upns.indexOf(it.upn) < 0) byGroup[g.id].upns.push(it.upn);
    })
  );
  return order.map((id) => exchangeMemberScript(byGroup[id].g, byGroup[id].upns, true)).join('\n\n');
}

/** 할 일 자체 검사 */
export function taskErrors(t: ICTasks, ctx: Pick<ICContext, 'groups' | 'skus'>): string[] {
  const e: string[] = [];
  const both = t.groupAdd.filter((g) => t.groupRemove.indexOf(g) >= 0);
  if (both.length) e.push(`같은 그룹을 넣기와 빼기에 함께 골랐습니다: ${both.map((g) => (ctx.groups[g] ? ctx.groups[g].displayName : g)).join(', ')}`);
  const lboth = t.licAdd.filter((s) => t.licRemove.indexOf(s) >= 0);
  if (lboth.length) e.push('같은 라이선스를 주기와 회수에 함께 골랐습니다.');
  if (t.contact) {
    (Object.keys(t.contact) as ContactField[]).forEach((f) => {
      const v = String(t.contact![f] || '').trim();
      if (v.length > CONTACT_MAX[f]) e.push(`${CONTACT_LABEL[f]}은(는) ${CONTACT_MAX[f]}자까지 쓸 수 있습니다.`);
      if ((f === 'businessPhones' || f === 'mobilePhone') && v && !/^[0-9+()\-.\s]+$/.test(v)) e.push(`${CONTACT_LABEL[f]}에는 숫자와 - ( ) + 만 적어 주세요.`);
    });
  }
  if (t.password && t.password.mode === 'same') {
    const p = checkPassword(t.password.same || '');
    if (p) e.push(p);
  }
  if (t.del && hasOtherTasks({ ...t, del: false })) e.push('계정 삭제는 다른 할 일과 함께 고를 수 없습니다. 삭제만 따로 해 주세요.');
  if (!hasOtherTasks(t)) e.push('할 일을 하나 이상 골라 주세요.');
  return e;
}

export function hasOtherTasks(t: ICTasks): boolean {
  return !!(
    t.groupAdd.length ||
    t.groupRemove.length ||
    t.licAdd.length ||
    t.licRemove.length ||
    (t.contact && Object.keys(t.contact).length) ||
    t.manager !== undefined ||
    t.password ||
    t.signIn ||
    t.del
  );
}

const skuLeft = (s: ISaSku): number => Math.max(0, (s.enabled || 0) - (s.consumed || 0));
const skuOf = (skus: ISaSku[], id: string): ISaSku | undefined => skus.find((s) => s.skuId === id);
const skuTitle = (skus: ISaSku[], id: string): string => {
  const s = skuOf(skus, id);
  return s ? skuName(s) : '알 수 없는 라이선스';
};

/** 이 계정이 라이선스를 직접 받았는지·그룹으로만 받았는지 */
export function licenseSource(u: ICUser, skuId: string): { has: boolean; direct: boolean; groups: string[] } {
  const has = (u.assignedLicenses || []).some((l) => l.skuId === skuId);
  const states = (u.licenseAssignmentStates || []).filter((s) => s.skuId === skuId);
  // licenseAssignmentStates를 못 읽은 경우엔 직접 받은 것으로 본다(Graph가 거절하면 오류로 드러남)
  if (!states.length) return { has, direct: has, groups: [] };
  return { has, direct: states.some((s) => !s.assignedByGroup), groups: states.filter((s) => !!s.assignedByGroup).map((s) => String(s.assignedByGroup)) };
}

// ---------------------------------------------------------------- 미리 보기

/**
 * 대상 × 할 일 → 사람마다 할 일 줄.
 * 이미 그런 것은 '그대로', 앱에서 하면 안 되는 것은 '막힘'(이유와 함께).
 */
const joinWarn = (...w: (string | undefined)[]): string | undefined => w.filter((x) => !!x).join(' ') || undefined;

/** 그룹 기반 라이선스 그룹이면 넣기·빼기 때 알림 */
export function groupLicWarn(g: ICGroup | undefined, skus: ISaSku[], add: boolean): string | undefined {
  const lic = (g && g.assignedLicenses) || [];
  if (!lic.length) return undefined;
  const names = lic.map((l) => skuTitle(skus, l.skuId)).join(', ');
  return add
    ? `이 그룹은 라이선스(${names})를 주는 그룹이라 라이선스도 함께 받습니다(남은 수가 모자라면 받지 못함).`
    : `이 그룹으로 받은 라이선스(${names})도 함께 회수됩니다(메일·OneDrive는 30일 유예 뒤 지워질 수 있음).`;
}

/** 비밀번호에 계정 이름(@ 앞, 3자 이상)이 들어 있는지 */
export function hasAccountName(pw: string, upn: string): boolean {
  const id = lower(upn).split('@')[0];
  return id.length >= 3 && String(pw || '').toLowerCase().indexOf(id) >= 0;
}

/** 학생 계정에 교직원용, 교직원 계정에 학생용 라이선스를 주려 하는지 */
export function skuMismatch(u: ICUser, sku: ISaSku | undefined): string | undefined {
  const part = String((sku && sku.skuPartNumber) || '').toUpperCase();
  if (!part) return undefined;
  if (isStudent(u) && /FAC/.test(part)) return '학생 계정에 교직원용 라이선스를 주려 합니다. 맞는지 확인해 주세요.';
  if (!isStudent(u) && !isGuest(u) && /STU/.test(part)) return '교직원 계정에 학생용 라이선스를 주려 합니다. 맞는지 확인해 주세요.';
  return undefined;
}

export function buildCenterPlan(targets: ICUser[], t: ICTasks, ctx: ICContext): ICPlan {
  const errors = taskErrors(t, ctx);
  const warnings: string[] = [];
  const left: { [sku: string]: number } = {};
  ctx.skus.forEach((s) => (left[s.skuId] = skuLeft(s)));
  const roleKnown = !!ctx.roles;
  if (!roleKnown && (t.password || t.signIn === 'block' || t.del || t.licRemove.length))
    warnings.push('관리자 역할이 있는 계정인지는 실행할 때 다시 확인합니다(그런 계정이 있으면 미리 보기를 새로 만들고 멈춥니다).');
  const rows: ICRow[] = targets.map((u) => {
    const tags = userTags(u, ctx);
    const me = u.id === ctx.me.id;
    const roles = (ctx.roles && ctx.roles[u.id]) || [];
    const admin = roles.length > 0;
    const synced = isSynced(u);
    const guest = isGuest(u);
    const steps: ICStep[] = [];
    const block = (s: Omit<ICStep, 'state'>, why: string): void => {
      steps.push({ ...s, state: 'blocked', note: why });
    };

    if (t.del) {
      const s = { kind: 'delete' as CStepKind, label: '계정 삭제', before: u.userPrincipalName, after: '삭제(30일 안에 되돌릴 수 있음)' };
      if (me) block(s, '내 계정은 지울 수 없습니다.');
      else if (admin) block(s, '관리자 역할이 있는 계정은 앱에서 지우지 않습니다. 역할을 먼저 빼 주세요.');
      else if (synced) block(s, '학교 서버(Active Directory)에서 받아 오는 계정이라 여기서 지우면 다시 생깁니다. 학교 서버에서 지워 주세요.');
      else steps.push({ ...s, state: 'do' });
      return { user: u, tags, steps };
    }

    // 라이선스(사용 위치 → 주기 → 회수)
    const addable = t.licAdd.filter((id) => !licenseSource(u, id).has);
    if (t.licAdd.length) {
      t.licAdd.forEach((id) => {
        const s = { kind: 'licAdd' as CStepKind, ref: id, label: `라이선스 주기 · ${skuTitle(ctx.skus, id)}` };
        if (!skuOf(ctx.skus, id)) block(s, '학교에 이 라이선스(구독)가 없습니다.');
        else if (guest) block(s, '게스트 계정에는 학교 라이선스를 주지 않습니다.');
        else if (licenseSource(u, id).has) steps.push({ ...s, state: 'same', note: '이미 있습니다.' });
        else if ((left[id] || 0) <= 0) block(s, '남은 라이선스가 모자랍니다. 다른 계정에서 회수하거나 더 사야 합니다.');
        else {
          left[id] = (left[id] || 0) - 1;
          steps.push({ ...s, state: 'do', warn: skuMismatch(u, skuOf(ctx.skus, id)) });
        }
      });
      if (!u.usageLocation && addable.length && !guest && steps.some((x) => x.kind === 'licAdd' && x.state === 'do')) {
        steps.unshift({ kind: 'usage', label: '사용 위치', before: '(비어 있음)', after: ctx.usageLocation || 'KR', state: 'do', usageBefore: u.usageLocation || null, warn: '라이선스를 주려면 사용 위치가 있어야 해서 먼저 넣습니다.' });
      }
    }
    t.licRemove.forEach((id) => {
      const s = { kind: 'licRemove' as CStepKind, ref: id, label: `라이선스 회수 · ${skuTitle(ctx.skus, id)}` };
      const src = licenseSource(u, id);
      const lic = (u.assignedLicenses || []).find((l) => l.skuId === id);
      if (!src.has) steps.push({ ...s, state: 'same', note: '이 라이선스가 없습니다.' });
      else if (me) block(s, '내 계정의 라이선스는 회수하지 않습니다(앱을 못 쓰게 될 수 있음).');
      else if (admin) block(s, '관리자 역할이 있는 계정의 라이선스는 앱에서 회수하지 않습니다.');
      else if (!src.direct) {
        const names = src.groups.map((g) => (ctx.groups[g] ? ctx.groups[g].displayName : '다른 그룹')).join(', ');
        block(s, `그룹(${names})으로 받은 라이선스라 회수할 수 없습니다. 그 그룹에서 빼면 회수됩니다.`);
      } else
        steps.push({
          ...s,
          state: 'do',
          disabledPlans: (lic && lic.disabledPlans) || [],
          warn: src.groups.length ? '그룹으로도 받고 있어 회수해도 라이선스는 남습니다.' : undefined
        });
    });

    // 그룹
    t.groupAdd.forEach((gid) => {
      const g = ctx.groups[gid];
      const s = { kind: 'groupAdd' as CStepKind, ref: gid, label: `그룹 넣기 · ${g ? g.displayName : '?'}` };
      const why = groupBlockReason(g);
      const isMember = (ctx.members[gid] || []).indexOf(u.id) >= 0;
      if (isMember) steps.push({ ...s, state: 'same', note: '이미 회원입니다.' });
      else if (why) block(s, why);
      else
        steps.push({
          ...s,
          state: 'do',
          warn: joinWarn(g && isTeamGroup(g) ? 'Teams 팀에 연결된 그룹이라 팀 회원으로도 들어갑니다(Teams에 보이기까지 몇 시간 걸릴 수 있음).' : undefined, groupLicWarn(g, ctx.skus, true))
        });
    });
    t.groupRemove.forEach((gid) => {
      const g = ctx.groups[gid];
      const s = { kind: 'groupRemove' as CStepKind, ref: gid, label: `그룹 빼기 · ${g ? g.displayName : '?'}` };
      const why = groupBlockReason(g);
      const isMember = (ctx.members[gid] || []).indexOf(u.id) >= 0;
      const owner = ((ctx.owners && ctx.owners[gid]) || []).indexOf(u.id) >= 0;
      if (!isMember) steps.push({ ...s, state: 'same', note: '회원이 아닙니다.' });
      else if (why) block(s, why);
      // 내 계정을 빼면 이 그룹으로 받던 관리 권한·라이선스를 잃어 되돌리지 못할 수 있다
      else if (me) block(s, '내 계정은 여기서 그룹에서 빼지 않습니다(이 그룹으로 받던 권한·라이선스를 잃을 수 있음). 다른 관리자에게 부탁하거나 Microsoft 365 관리 센터에서 빼 주세요.');
      else
        steps.push({
          ...s,
          state: 'do',
          warn: joinWarn(owner ? '이 그룹의 소유자이기도 합니다. 회원에서만 빠지고 소유자는 그대로입니다.' : g && isTeamGroup(g) ? 'Teams 팀에서도 빠집니다.' : undefined, groupLicWarn(g, ctx.skus, false))
        });
    });

    // 연락처
    if (t.contact && Object.keys(t.contact).length) {
      const cur = contactOf(u);
      const after: Partial<ContactValues> = {};
      const before: Partial<ContactValues> = {};
      (Object.keys(t.contact) as ContactField[]).forEach((f) => {
        const v = String(t.contact![f] || '').trim();
        if (v !== cur[f]) {
          after[f] = v;
          before[f] = cur[f];
        }
      });
      const fields = Object.keys(after) as ContactField[];
      const s = {
        kind: 'contact' as CStepKind,
        label: '연락처',
        before: fields.map((f) => `${CONTACT_LABEL[f]} ${cur[f] || '(비어 있음)'}`).join(' · '),
        after: fields.map((f) => `${CONTACT_LABEL[f]} ${after[f] || '(지움)'}`).join(' · ')
      };
      if (!fields.length) steps.push({ ...s, before: undefined, after: undefined, state: 'same', note: '이미 같은 값입니다.' });
      else if (synced) block(s, '학교 서버(Active Directory)에서 받아 오는 계정이라 연락처를 여기서 바꿀 수 없습니다.');
      else
        steps.push({
          ...s,
          state: 'do',
          contactBefore: before,
          contactAfter: after,
          phonesBefore: u.businessPhones || [],
          warn:
            admin && (fields.indexOf('businessPhones') >= 0 || fields.indexOf('mobilePhone') >= 0)
              ? '관리자 역할이 있는 계정의 전화번호는 전역 관리자만 바꿀 수 있어 실패할 수 있습니다.'
              : undefined
        });
    }

    // 관리자(상사)
    if (t.manager !== undefined) {
      const cur = ctx.managers ? ctx.managers[u.id] : undefined;
      const want = t.manager;
      const curName = cur ? cur.name : '(없음)';
      const s = { kind: 'manager' as CStepKind, label: '관리자(상사)', before: ctx.managers ? curName : '(확인 중)', after: want ? want.name : '(지움)' };
      if (want && want.id === u.id) block(s, '자기 자신을 관리자로 정할 수 없습니다.');
      else if (synced) block(s, '학교 서버(Active Directory)에서 받아 오는 계정이라 관리자를 여기서 바꿀 수 없습니다.');
      else if (ctx.managers && ((cur && want && cur.id === want.id) || (!cur && !want))) steps.push({ ...s, state: 'same', note: '이미 그렇습니다.' });
      else steps.push({ ...s, state: 'do', managerBefore: cur === undefined ? undefined : cur, managerAfter: want });
    }

    // 로그인 막기/풀기
    if (t.signIn) {
      const block_ = t.signIn === 'block';
      const s = { kind: 'signIn' as CStepKind, label: block_ ? '로그인 막기' : '로그인 풀기', before: u.accountEnabled === false ? '막힘' : '로그인 됨', after: block_ ? '막힘' : '로그인 됨' };
      const same = block_ ? u.accountEnabled === false : u.accountEnabled !== false;
      if (same) steps.push({ ...s, state: 'same', note: '이미 그렇습니다.' });
      else if (me && block_) block(s, '내 계정은 막을 수 없습니다.');
      else if (admin && block_) block(s, '관리자 역할이 있는 계정은 앱에서 막지 않습니다.');
      else if (synced) block(s, '학교 서버(Active Directory)에서 받아 오는 계정이라 학교 서버에서 바꿔 주세요.');
      else steps.push({ ...s, state: 'do', enabledBefore: u.accountEnabled !== false, enabledAfter: !block_ });
    }

    // 비밀번호
    if (t.password) {
      const s = {
        kind: 'password' as CStepKind,
        label: '비밀번호 초기화',
        after: `${t.password.mode === 'random' ? '사람마다 다른 임시 비밀번호' : '정한 비밀번호'}${t.password.force ? ' · 첫 로그인 때 바꾸기' : ''}`
      };
      if (me) block(s, '내 비밀번호는 여기서 바꾸지 않습니다(내 계정 설정에서 바꿔 주세요).');
      else if (admin) block(s, '관리자 역할이 있는 계정은 앱에서 비밀번호를 초기화하지 않습니다.');
      else if (synced) block(s, '학교 서버(Active Directory)에서 받아 오는 계정이라 학교 서버에서 바꿔 주세요.');
      else if (guest) block(s, '게스트 계정은 다른 기관 계정이라 비밀번호를 바꿀 수 없습니다.');
      else if (t.password.mode === 'same' && hasAccountName(t.password.same || '', u.userPrincipalName))
        block(s, '비밀번호에 이 계정 이름이 들어 있어 쓸 수 없습니다.');
      else steps.push({ ...s, state: 'do' });
    }
    return { user: u, tags, steps };
  });
  // 모든 사람에게 같은 알림은 한 번만(줄마다 되풀이하지 않음)
  const anyDo = (k: CStepKind): boolean => rows.some((r) => r.steps.some((x) => x.kind === k && x.state === 'do'));
  if (t.password && anyDo('password')) warnings.push('비밀번호 초기화는 되돌릴 수 없습니다. 바뀐 비밀번호는 실행 결과 창에서 한 번만 보이고 앱에는 남지 않습니다.');
  if (t.signIn === 'block' && t.revoke && anyDo('signIn')) warnings.push('로그인을 막으면 이미 로그인된 기기에서도 로그아웃됩니다.');
  if (anyDo('licRemove')) warnings.push('라이선스를 회수하면 메일·OneDrive를 바로 못 쓰고, 30일쯤 지나면 자료가 지워질 수 있습니다. 필요한 자료는 먼저 옮겨 두세요.');
  const stu = targets.filter((x) => isStudent(x)).length;
  const staff = targets.length - stu;
  if (stu && staff && (t.password || t.signIn === 'block' || t.del || t.licRemove.length))
    warnings.push(`학생 ${stu}명과 학생이 아닌 계정 ${staff}명이 섞여 있습니다. 반 그룹에는 선생님도 들어 있을 수 있으니 대상 표에서 확인해 주세요.`);
  if (t.password && t.password.mode === 'same' && !t.password.force && targets.length > 1)
    errors.push('여러 명에게 같은 비밀번호를 줄 때는 \'첫 로그인 때 바꾸기\'를 꼭 켜 주세요(서로의 계정에 들어갈 수 있음).');
  if (rows.length > CENTER_MAX_TARGETS) errors.push(`한 번에 ${CENTER_MAX_TARGETS}명까지 바꿀 수 있습니다. 나눠서 해 주세요.`);
  // 계정 삭제는 잘못 고르면 피해가 커서 한 번에 CENTER_MAX_DELETE개까지(지우기 확인 창에서 개수를 한 번 더 적음)
  else if (t.del && rows.filter((r) => r.steps.some((x) => x.state === 'do')).length > CENTER_MAX_DELETE)
    errors.push(`계정 삭제는 한 번에 ${CENTER_MAX_DELETE}개까지 할 수 있습니다. 대상을 나눠서 지워 주세요.`);
  const mail = t.groupAdd.concat(t.groupRemove).map((g) => ctx.groups[g]).filter((g) => g && isMailOnlyGroup(g)) as ICGroup[];
  mail.forEach((g) =>
    warnings.push(
      isRunnerGroup(g)
        ? `'${g.displayName}'은(는) 메일 그룹이라 앱(Graph)으로는 못 바꿔, 학교 Azure 실행기로 바꿉니다(아래 '📬 메일 그룹').`
        : `'${g.displayName}'은(는) 동기화·동적 그룹이라 앱에서 회원을 바꿀 수 없습니다. 아래 'PowerShell 명령'을 참고해 주세요.`
    )
  );
  return { rows, errors, warnings };
}

export const doSteps = (p: ICPlan, off?: { [userId: string]: boolean }): number =>
  p.rows.filter((r) => !(off && off[r.user.id])).reduce((n, r) => n + r.steps.filter((s) => s.state === 'do').length, 0);
export const doRows = (p: ICPlan, off?: { [userId: string]: boolean }): ICRow[] =>
  p.rows.filter((r) => !(off && off[r.user.id]) && r.steps.some((s) => s.state === 'do'));

/** 메일 그룹 회원 바꾸기 명령(미리 보기에 붙여 보여 줌) */
export function planScripts(p: ICPlan, t: ICTasks, groups: { [id: string]: ICGroup }, off?: { [userId: string]: boolean }): string[] {
  const out: string[] = [];
  const upns = (gid: string, kind: CStepKind): string[] =>
    p.rows.filter((r) => !(off && off[r.user.id]) && r.steps.some((s) => s.kind === kind && s.ref === gid && s.state === 'blocked')).map((r) => r.user.userPrincipalName);
  t.groupAdd.forEach((gid) => {
    const g = groups[gid];
    if (g && isMailOnlyGroup(g) && upns(gid, 'groupAdd').length) out.push(exchangeMemberScript(g, upns(gid, 'groupAdd'), true));
  });
  t.groupRemove.forEach((gid) => {
    const g = groups[gid];
    if (g && isMailOnlyGroup(g) && upns(gid, 'groupRemove').length) out.push(exchangeMemberScript(g, upns(gid, 'groupRemove'), false));
  });
  return out;
}

/**
 * 메일 그룹 회원 바꾸기 건(1.91.0, 자동 실행기용): 배포 목록·메일 사용 보안 그룹.
 * 동기화·동적 그룹은 leftover(그룹 이름)로 돌려준다. 반 그룹 주소 모양이 아닌 그룹은 화면(MailRunBox)이 명령으로 돌린다.
 */
export function planMailOps(p: ICPlan, t: ICTasks, groups: { [id: string]: ICGroup }, off?: { [userId: string]: boolean }): { ops: IMailOp[]; leftover: string[] } {
  const ops: IMailOp[] = [];
  const leftover: string[] = [];
  // 선생님이 체크를 뺀 사람은 넣지 않는다
  const rows = (gid: string, kind: CStepKind): ICRow[] => p.rows.filter((r) => !(off && off[r.user.id]) && r.steps.some((s) => s.kind === kind && s.ref === gid && s.state === 'blocked'));
  const each = (gid: string, kind: CStepKind, op: 'add' | 'remove'): void => {
    const g = groups[gid];
    if (!g || !isMailOnlyGroup(g)) return;
    const list = rows(gid, kind);
    if (!list.length) return;
    if (!g.mail || !isRunnerGroup(g)) {
      if (leftover.indexOf(g.displayName) < 0) leftover.push(g.displayName);
      return;
    }
    list.forEach((r) => ops.push({ g: g.mail as string, gName: g.displayName, m: r.user.userPrincipalName, name: r.user.displayName, op }));
  };
  t.groupAdd.forEach((gid) => each(gid, 'groupAdd', 'add'));
  t.groupRemove.forEach((gid) => each(gid, 'groupRemove', 'remove'));
  return { ops, leftover };
}

/** 실행 직전 다시 만든 계획이 미리 본 것과 같은지(할 일 줄의 종류·대상·상태) */
export function samePlanShape(a: ICPlan, b: ICPlan, off?: { [userId: string]: boolean }): boolean {
  const sig = (p: ICPlan): string =>
    p.rows
      .filter((r) => !(off && off[r.user.id]))
      .map((r) => `${r.user.id}:${r.steps.map((s) => `${s.kind}/${s.ref || ''}/${s.state}/${s.after || ''}`).join(',')}`)
      .sort()
      .join('|');
  return sig(a) === sig(b);
}

// ---------------------------------------------------------------- 임시 비밀번호

const UP = 'ABCDEFGHJKLMNPQRSTUVWXYZ';
const LO = 'abcdefghijkmnpqrstuvwxyz';
const DG = '23456789';
const SY = '!@#$%*?';
function rnd(n: number): number {
  const c = (typeof globalThis !== 'undefined' ? (globalThis as { crypto?: { getRandomValues?: (a: Uint32Array) => Uint32Array } }).crypto : undefined) || undefined;
  if (!c || !c.getRandomValues) throw new Error('이 브라우저에서는 안전한 임시 비밀번호를 만들 수 없습니다. 최신 브라우저(Edge·Chrome)나 Teams에서 해 주세요.');
  return unbiasedPick(n, () => {
    const a = new Uint32Array(1);
    c.getRandomValues!(a);
    return a[0];
  });
}
/**
 * 0~n-1 고르기(E-43): 32비트 값을 n으로 나눈 나머지는 앞쪽 값이 조금 더 자주 나온다.
 * n의 배수로 딱 떨어지는 범위 밖의 값은 버리고 다시 뽑는다(거부 표본추출)
 */
export function unbiasedPick(n: number, next: () => number): number {
  if (!(n >= 1 && n <= 0x100000000)) throw new Error('bad range');
  const limit = 0x100000000 - (0x100000000 % n);
  for (;;) {
    const v = next() >>> 0;
    if (v < limit) return v % n;
  }
}
/** 읽기 쉬운 임시 비밀번호(헷갈리는 0·O·1·l·I 없음, 대·소문자·숫자·기호 모두, 12자) */
export function tempPassword(): string {
  const pick = (s: string): string => s[rnd(s.length)];
  const chars = [pick(UP), pick(UP), pick(LO), pick(LO), pick(LO), pick(LO), pick(DG), pick(DG), pick(DG), pick(DG), pick(SY), pick(LO)];
  for (let i = chars.length - 1; i > 0; i--) {
    const j = rnd(i + 1);
    const x = chars[i];
    chars[i] = chars[j];
    chars[j] = x;
  }
  // 기호가 맨 앞·뒤에 오면 복사할 때 헷갈려 가운데로
  const s = chars.join('');
  return /^[^A-Za-z0-9]|[^A-Za-z0-9]$/.test(s) ? tempPassword() : s;
}

// ---------------------------------------------------------------- 기록

export interface ICRunStep extends Omit<ICStep, 'state' | 'note' | 'script'> {
  result?: CResult;
  error?: string;
  undo?: CUndo;
  undoNote?: string;
}
export interface ICRunRow {
  userId: string;
  name: string;
  upn: string;
  steps: ICRunStep[];
}
export type CRunKind = 'change' | 'createUser' | 'createGroup' | 'deleteGroup';
export interface ICRun {
  at: string;
  by: string;
  byMail: string;
  kind: CRunKind;
  /** 기록 목록에 보일 한 줄(그룹 넣기 · 라이선스 주기 …) */
  summary: string;
  test?: boolean;
  status: 'running' | 'done' | 'failed';
  rows: ICRunRow[];
  rolledBackAt?: string;
  rolledBackBy?: string;
  rollingBack?: boolean;
  rollStartedAt?: string;
  rollBy?: string;
}
export interface ICHistory {
  runs: ICRun[];
}

export const runsOf = (h: ICHistory | undefined): ICRun[] => (h && Array.isArray(h.runs) ? h.runs.filter((r) => r && r.at && Array.isArray(r.rows)) : []);

export function upsertRun(list: ICRun[], r: ICRun): ICRun[] {
  const rest = list.filter((x) => x.at !== r.at);
  return trimRuns([r].concat(rest));
}

/**
 * 지금 파일의 기록(latest)에 이 기록(r)만 넣거나 바꾼다(at이 같은 것). 긴 작업 중에 다른 관리자가 저장한 기록을 지우지 않게,
 * 중간·끝 저장은 늘 최신 기록을 다시 읽어 이것으로 합친다.
 */
export function mergeRun(latest: ICRun[], r: ICRun): ICRun[] {
  return upsertRun(latest, r);
}

/** 오래된 것부터 정리: 실제 기록 CENTER_KEEP개, 시험 CENTER_KEEP_TEST개. 진행 중인 것은 남긴다 */
export function trimRuns(list: ICRun[]): ICRun[] {
  const sorted = list.slice().sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
  let real = 0;
  let test = 0;
  return sorted.filter((r) => {
    // 진행 중인 것은 남긴다(하루가 지난 것은 끊긴 것으로 보고 보통 기록처럼 센다)
    if ((r.status === 'running' && Date.now() - Date.parse(r.at) < 24 * 3600 * 1000) || r.rollingBack) return true;
    if (r.test) return ++test <= CENTER_KEEP_TEST;
    return ++real <= CENTER_KEEP;
  });
}

/** 다른 관리자가 시작한 실행·되돌리기가 아직 진행 중일 수 있는지(30분) */
export function othersRunning(list: ICRun[], meMail: string, now: number = Date.now()): ICRun | undefined {
  const me = lower(meMail);
  return list.find((x) => {
    const rolling = !!x.rollingBack;
    const by = rolling ? x.rollBy || x.byMail : x.byMail;
    const at = rolling ? x.rollStartedAt || x.at : x.at;
    if (!((x.status === 'running' && !x.rolledBackAt) || rolling) || lower(by) === me) return false;
    return now - Date.parse(at) < CENTER_LOCK_MS;
  });
}

/**
 * 기록 파일 지키기: 기록 파일은 모든 선생님이 쓰는 앱 설정 폴더에 있어, 관리자·담당자가 아닌 분이 마지막으로 고쳤으면
 * 그 기록을 믿지 않는다(되돌리기가 기록의 계정·그룹 id를 그대로 쓰기 때문). 관리자·담당자는 '기록 새로 시작'으로 정리한다.
 */
export interface IHistoryMeta {
  lastModifiedBy?: { user?: { email?: string; displayName?: string }; application?: { displayName?: string } };
}
export function historyTamper(meta: IHistoryMeta | undefined, allowed: string[]): string | undefined {
  // 판 정보가 없으면(파일이 없음) 확인할 것이 없다
  if (!meta || !meta.lastModifiedBy) return undefined;
  const u = meta.lastModifiedBy.user;
  // 고친 분은 있는데 메일이 없으면(앱·시스템이 고침, 지운 계정 등) 누구인지 확인할 수 없어 믿지 않는다
  if (!u || !u.email) {
    const who = (u && u.displayName) || (meta.lastModifiedBy.application && meta.lastModifiedBy.application.displayName) || '알 수 없음';
    return `관리센터 기록 파일을 마지막으로 고친 분(${who})이 관리자·담당자인지 확인할 수 없습니다. 기록을 믿을 수 없어 실행·되돌리기를 멈췄습니다. 기록 탭에서 내용을 확인한 뒤 '기록 새로 시작'을 눌러 주세요.`;
  }
  const ok = allowed.map((x) => lower(x)).filter((x) => !!x);
  if (ok.indexOf(lower(u.email)) >= 0) return undefined;
  return `관리센터 기록 파일을 관리자·담당자가 아닌 분(${u.displayName || u.email})이 마지막으로 고쳤습니다. 기록을 믿을 수 없어 실행·되돌리기를 멈췄습니다. 기록 탭에서 내용을 확인한 뒤 '기록 새로 시작'을 눌러 주세요.`;
}
async function guardHistory(d: ICDeps): Promise<void> {
  if (!d.checkHistory) return;
  const why = await d.checkHistory();
  if (why) throw new Error(why);
}

/**
 * 최신 기록을 다시 읽어 이 기록만 바꿔 넣고 저장한다(그사이 다른 관리자가 남긴 기록을 지우지 않음).
 * 다시 읽지 못하면 옛 목록으로 덮어쓰지 않고 실패로 둔다(다음 저장·마지막 저장이 다시 한다).
 */
async function saveRunMerged(d: ICDeps, run: ICRun): Promise<void> {
  const snap: ICRun = JSON.parse(JSON.stringify(run));
  await changeHistory(d, (latest) => mergeRun(latest, snap));
}

/**
 * 기록 파일 바꾸기: 최신 기록을 읽어 change로 바꾼 목록을 저장한다. updateHistory가 있으면 판(ETag)을 보고 써서,
 * 그사이 다른 관리자가 먼저 저장했으면 다시 읽어 change를 다시 적용한다(덮어쓰지 않음). change가 undefined면 쓰지 않는다.
 * change 안에서 던진 오류는 그대로 나간다(진행 중 확인 등).
 */
async function changeHistory(d: ICDeps, change: (latest: ICRun[]) => ICRun[] | undefined): Promise<void> {
  const fn = (cur: ICHistory | undefined): ICHistory | undefined => {
    const next = change(runsOf(cur));
    return next ? { ...(cur || {}), runs: next } : undefined;
  };
  if (d.updateHistory) {
    await d.updateHistory(fn);
    return;
  }
  const next = fn(await d.loadHistory());
  if (next) await d.saveHistory(next);
}

/** 진행 중 확인이 막은 것(기록 저장 실패와 구별) */
interface ICBusyError extends Error {
  centerBusy: true;
}
const busyError = (msg: string): ICBusyError => Object.assign(new Error(msg), { centerBusy: true as const });
const isBusy = (e: unknown): boolean => !!e && (e as { centerBusy?: boolean }).centerBusy === true;
const busyText = (o: ICRun): string => `${o.by} 선생님이 시작한 관리센터 작업이 아직 진행 중일 수 있습니다. 30분 뒤 다시 해 주세요.`;

/**
 * 시작 기록: 최신 기록을 다시 읽어 다른 관리자의 진행 중 작업이 없을 때만 이 기록('하는 중')을 넣는다.
 * 판(ETag)을 보고 쓰므로 두 관리자가 몇 초 차이로 시작해도 한쪽만 통과한다(뒤쪽은 다시 읽어 진행 중을 보고 멈춤).
 */
async function startRun(d: ICDeps, run: ICRun, failText: string): Promise<void> {
  try {
    await changeHistory(d, (latest) => {
      const other = othersRunning(latest, d.me.mail, (d.now ? d.now() : new Date()).getTime());
      if (other && other.at !== run.at) throw busyError(busyText(other));
      return upsertRun(latest, JSON.parse(JSON.stringify(run)));
    });
  } catch (e) {
    if (isBusy(e)) throw new Error((e as Error).message);
    throw new Error(`${failText} ${friendlyError(e)}`);
  }
}

/** 저장이 겹치지 않게: 저장 중에 또 부르면 끝난 뒤 마지막 모습으로 한 번만 더 */
function coalescedSaver(d: ICDeps, run: ICRun): { save: () => void; idle: () => Promise<void> } {
  let busy: Promise<void> | undefined;
  let dirty = false;
  const loop = async (): Promise<void> => {
    while (dirty) {
      dirty = false;
      try {
        await saveRunMerged(d, run);
      } catch {
        /* 다음 저장·마지막 저장이 다시 한다 */
      }
    }
    busy = undefined;
  };
  return {
    save: () => {
      dirty = true;
      if (!busy) busy = loop();
    },
    idle: async () => {
      // eslint-disable-next-line no-unmodified-loop-condition
      while (busy) await busy;
    }
  };
}

/** 끝 저장: 최신 기록을 다시 읽어 합쳐 저장하고, 안 되면 한 번 더 */
async function saveTwice(d: ICDeps, run: ICRun): Promise<boolean> {
  for (let i = 0; i < 2; i++) {
    try {
      await saveRunMerged(d, run);
      return true;
    } catch {
      if (i === 0) await (d.sleep ? d.sleep(1500) : new Promise<void>((resolve) => setTimeout(resolve, 1500)));
    }
  }
  return false;
}

/** 끝 기록을 못 남긴 실행(창이 닫힘 등)에서 결과가 안 적힌 단계: 했을 수도 있어 지금 값과 견주어 되돌린다 */
const MAYBE_MS = 72 * 3600 * 1000;
// 사흘이 지난 기록은 그사이 다른 사람이 같은 일을 했을 수 있어 '했을 수도 있음'으로 되돌리지 않는다
const maybeDone = (r: ICRun, s: ICRunStep, now: number = Date.now()): boolean =>
  r.status === 'running' && !s.result && !r.test && now - Date.parse(r.at) < MAYBE_MS;

/**
 * 비밀번호를 끝까지 보여 주지 못했을 수 있는 계정(E-15): 계정 만들기·비밀번호 초기화 실행이 '진행 중'으로 남았다(창이 강제로 닫힘 등).
 * 새 비밀번호는 저장하지 않으므로 아무도 모르는 계정일 수 있다 → 비밀번호 초기화를 다시 하라고 알린다.
 * 지금 실행 중일 수 있는 것(CENTER_LOCK_MS 안)과 사흘이 지난 것은 뺀다.
 */
export function pwLostRows(runs: ICRun[], now: number = Date.now()): { at: string; by: string; upn: string; name: string }[] {
  const out: { at: string; by: string; upn: string; name: string }[] = [];
  runs.forEach((r) => {
    if (r.test || r.status !== 'running' || r.rolledBackAt) return;
    const age = now - Date.parse(r.at);
    if (!(age >= CENTER_LOCK_MS && age < MAYBE_MS)) return;
    r.rows.forEach((row) => {
      const pw = row.steps.find((x) => x.kind === 'createUser' || x.kind === 'password');
      // 결과가 적히지 않았거나(했을 수도 있음) 성공했는데 실행이 끝나지 않음 = 비밀번호를 보여 주지 못했을 수 있음
      if (pw && (pw.result === 'ok' || !pw.result)) out.push({ at: r.at, by: r.by, upn: row.upn, name: row.name });
    });
  });
  return out;
}

const UNDOABLE: CStepKind[] = ['licAdd', 'licRemove', 'groupAdd', 'groupRemove', 'contact', 'manager', 'signIn', 'delete', 'createUser', 'createGroup', 'deleteGroup'];
/** 되돌릴 것이 있는 기록인지 */
export function canRollback(r: ICRun): boolean {
  if (r.rolledBackAt) return false;
  return r.rows.some((row) =>
    row.steps.some((s) => (s.result === 'ok' || s.result === 'simulated' || maybeDone(r, s)) && s.undo !== 'ok' && s.undo !== 'simulated' && s.undo !== 'none' && UNDOABLE.indexOf(s.kind) >= 0)
  );
}

export function summaryOf(t: ICTasks, groups: { [id: string]: ICGroup }, skus: ISaSku[]): string {
  const p: string[] = [];
  const gn = (ids: string[]): string => ids.map((g) => (groups[g] ? groups[g].displayName : '?')).join(', ');
  if (t.del) return '계정 삭제';
  if (t.groupAdd.length) p.push(`그룹 넣기(${gn(t.groupAdd)})`);
  if (t.groupRemove.length) p.push(`그룹 빼기(${gn(t.groupRemove)})`);
  if (t.licAdd.length) p.push(`라이선스 주기(${t.licAdd.map((s) => skuTitle(skus, s)).join(', ')})`);
  if (t.licRemove.length) p.push(`라이선스 회수(${t.licRemove.map((s) => skuTitle(skus, s)).join(', ')})`);
  if (t.contact && Object.keys(t.contact).length) p.push(`연락처(${(Object.keys(t.contact) as ContactField[]).map((f) => CONTACT_LABEL[f]).join('·')})`);
  if (t.manager !== undefined) p.push(t.manager ? `관리자 → ${t.manager.name}` : '관리자 지우기');
  if (t.signIn) p.push(t.signIn === 'block' ? '로그인 막기' : '로그인 풀기');
  if (t.password) p.push('비밀번호 초기화');
  return p.join(' · ');
}

// ---------------------------------------------------------------- 실행

export interface ICDeps {
  call: CenterCall;
  loadHistory: () => Promise<ICHistory | undefined>;
  saveHistory: (h: ICHistory) => Promise<void>;
  /**
   * 기록 파일을 판(ETag)을 보고 바꾸기(store.updateJson). 있으면 모든 저장이 이것을 쓴다(두 관리자가 같이 저장해도 서로 덮지 않음).
   * 없으면(시험) loadHistory → saveHistory
   */
  updateHistory?: (mutate: (cur: ICHistory | undefined) => ICHistory | undefined) => Promise<unknown>;
  me: { id: string; name: string; mail: string };
  test: boolean;
  now?: () => Date;
  sleep?: (ms: number) => Promise<void>;
  onProgress?: (done: number, total: number) => void;
  /** 기록 파일을 관리자·담당자가 아닌 분이 고쳤으면 그 까닭(실행·되돌리기를 막음) */
  checkHistory?: () => Promise<string | undefined>;
  /** 한꺼번에 처리할 사람 수(실행기로 대신 바꿀 때는 크게: 요청을 모아 작업 하나로 보냄) */
  parallel?: number;
}

const nowIso = (d: ICDeps): string => (d.now ? d.now() : new Date()).toISOString();
const nowMs = (d: ICDeps): number => (d.now ? d.now() : new Date()).getTime();
const wait = (d: ICDeps, ms: number): Promise<void> => (d.sleep ? d.sleep(ms) : new Promise((resolve) => setTimeout(resolve, ms)));
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;
const msgOf = (e: unknown): string => String((e as { message?: string })?.message || '');
const enc = encodeURIComponent;
const ref = (id: string): { '@odata.id': string } => ({ '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${id}` });

/** 실행기가 막은 까닭 */
export function runnerRefusedText(m: string): string {
  const why = m.replace(/^runner refused: /, '');
  if (/admin role/.test(why)) return '실행기가 막았습니다: 관리자 역할이 있는 계정은 대신 바꾸지 않습니다(관리자 역할이 있는 분이 직접 바꿔 주세요).';
  if (/synced/.test(why)) return '실행기가 막았습니다: 학교 서버(Active Directory)에서 받아 오는 계정·그룹입니다.';
  if (/runner itself/.test(why)) return '실행기가 막았습니다: 실행기 자신입니다.';
  if (/role-assignable/.test(why)) return '실행기가 막았습니다: 관리자 역할을 줄 수 있는 그룹입니다.';
  if (/dynamic/.test(why)) return '실행기가 막았습니다: 동적 그룹은 회원을 바꿀 수 없습니다.';
  if (/30 days/.test(why)) return '실행기가 막았습니다: 만든 지 30일이 넘은 그룹은 대신 지우지 않습니다.';
  if (/no account uses this domain/.test(why))
    return "실행기가 막았습니다: 아직 이 도메인을 쓰는 계정이 없습니다. 새 도메인으로 처음 만드는 것이 맞으면 계정 만들기에서 그 도메인을 고르고 '새 도메인으로 처음 만듭니다'를 표시한 뒤 다시 해 주세요.";
  if (/domain not verified/.test(why)) return '실행기가 막았습니다: Microsoft 365에서 아직 확인(인증)되지 않은 도메인입니다. Microsoft 365 관리 센터 › 설정 › 도메인에서 확인을 마친 뒤 다시 해 주세요.';
  if (/domain not in this tenant/.test(why)) return '실행기가 막았습니다: 우리 학교 Microsoft 365에 없는 도메인입니다.';
  if (/domain (use )?unreadable/.test(why)) return '실행기가 이 도메인을 확인하지 못해 만들지 않았습니다. 잠시 뒤 다시 해 주세요.';
  if (/bad userPrincipalName/.test(why)) return '실행기가 막았습니다: 계정 주소 모양이 맞지 않습니다(영문 소문자·숫자·._-만).';
  if (/app admin or manager/.test(why)) return '실행기가 막았습니다: 앱 관리자·담당자 계정은 대신 바꾸지 않습니다.';
  if (/not found/.test(why)) return '계정이나 그룹을 찾지 못했습니다(그사이 지워졌을 수 있음).';
  return `실행기가 막았습니다: ${why}`;
}

/** 실패를 관리자가 알아들을 말로 */
export function centerError(e: unknown, kind?: CStepKind): string {
  const s = st(e);
  const m = msgOf(e);
  // 실행기(대신 실행)가 지킴 규칙으로 막은 요청
  if (/^runner refused: /.test(m)) return runnerRefusedText(m);
  if (s === 403 || /Authorization_RequestDenied|Insufficient privileges/i.test(m)) {
    if (kind === 'password') return '이 계정의 비밀번호를 바꿀 권한이 없습니다. 관리자 역할이 있는 계정이면 전역 관리자만 바꿀 수 있습니다.';
    if (kind === 'groupAdd' || kind === 'groupRemove') return '이 그룹 회원을 바꿀 권한이 없습니다. 로그인한 계정에 그룹 관리자(또는 사용자 관리자) 역할이 있는지 확인해 주세요.';
    if (kind === 'licAdd' || kind === 'licRemove') return '라이선스를 바꿀 권한이 없습니다. 로그인한 계정에 라이선스 관리자(또는 사용자 관리자) 역할이 있는지 확인해 주세요.';
    return '바꿀 권한이 없습니다. 로그인한 계정에 사용자 관리자(또는 전역 관리자) 역할이 있는지 확인해 주세요. 관리자 역할이 있는 계정은 전역 관리자만 바꿀 수 있습니다.';
  }
  if (s === 401 || /interaction_required|login_required|no_account|token_renewal|monitor_window_timeout/i.test(m))
    return '로그인이 만료되어 하지 못했습니다. 앱을 새로 고친 뒤 같은 대상·할 일로 다시 하면 남은 것만 합니다.';
  if (s === 404) return '계정이나 그룹을 찾지 못했습니다(그사이 지워졌을 수 있음).';
  if (s === 400) {
    if (/onPremises|synchroniz/i.test(m)) return '학교 서버(Active Directory)에서 받아 오는 계정·그룹이라 바꿀 수 없습니다.';
    if (/password/i.test(m) && /complex|history|policy|strength|recent/i.test(m)) return '학교 비밀번호 규칙에 맞지 않습니다(최근에 쓴 비밀번호이거나 너무 쉬움).';
    if (/usage ?location/i.test(m)) return '사용 위치가 없어 라이선스를 줄 수 없습니다.';
    if (/license|sku|quota|enough/i.test(m)) return '라이선스가 모자라거나 이 계정에 줄 수 없는 라이선스입니다.';
    if (/userPrincipalName|already exists|ObjectConflict|conflict/i.test(m)) return '같은 주소의 계정이나 그룹이 이미 있습니다.';
    return `Microsoft 365가 받지 않았습니다. 값의 모양을 확인해 주세요.${/[가-힣]/.test(m) ? ` (${m})` : ''}`;
  }
  return friendlyError(e);
}

/** 권한 받기: 처음이면 동의 창이 뜬다 */
export async function ensureCenterScopes(call: CenterCall): Promise<void> {
  try {
    await call('GET', '/me?$select=id', undefined, undefined, CENTER_SCOPES);
  } catch (e) {
    const s = st(e);
    if (typeof s === 'number' && s > 0 && s !== 401 && s !== 403) throw new Error(friendlyError(e));
    throw new Error(consentError(e));
  }
}

async function pool<T>(list: T[], size: number, fn: (x: T, i: number) => Promise<void>): Promise<void> {
  let at = 0;
  const worker = async (): Promise<void> => {
    while (at < list.length) {
      const i = at++;
      await fn(list[i], i);
    }
  };
  await Promise.all(Array.from({ length: Math.min(size, list.length) }, worker));
}

/** 한 단계 실제로 하기 */
async function doStep(d: ICDeps, userId: string, s: ICRunStep, pw: { [userId: string]: string }, tasks: ICTasks, usage: string): Promise<void> {
  const u = `/users/${enc(userId)}`;
  switch (s.kind) {
    case 'usage':
      await d.call('PATCH', u, { usageLocation: s.after || usage }, undefined, W);
      return;
    case 'licAdd':
      await d.call('POST', `${u}/assignLicense`, { addLicenses: [{ skuId: s.ref, disabledPlans: [] }], removeLicenses: [] }, undefined, W);
      return;
    case 'licRemove':
      await d.call('POST', `${u}/assignLicense`, { addLicenses: [], removeLicenses: [s.ref] }, undefined, W);
      return;
    case 'groupAdd':
      try {
        await d.call('POST', `/groups/${enc(s.ref || '')}/members/$ref`, ref(userId), undefined, W);
      } catch (e) {
        // 이미 회원이면 성공으로 본다
        if (!(st(e) === 400 && /already exist/i.test(msgOf(e)))) throw e;
      }
      return;
    case 'groupRemove':
      try {
        await d.call('DELETE', `/groups/${enc(s.ref || '')}/members/${enc(userId)}/$ref`, undefined, undefined, W);
      } catch (e) {
        if (st(e) !== 404) throw e;
      }
      return;
    case 'contact':
      await d.call('PATCH', u, contactBody(s.contactAfter || {}), undefined, W);
      return;
    case 'manager':
      if (s.managerAfter) await d.call('PUT', `${u}/manager/$ref`, ref(s.managerAfter.id), undefined, W);
      else
        try {
          await d.call('DELETE', `${u}/manager/$ref`, undefined, undefined, W);
        } catch (e) {
          if (st(e) !== 404) throw e;
        }
      return;
    case 'signIn':
      await d.call('PATCH', u, { accountEnabled: !!s.enabledAfter }, undefined, W);
      if (!s.enabledAfter && tasks.revoke) {
        try {
          await d.call('POST', `${u}/revokeSignInSessions`, undefined, undefined, W);
        } catch {
          // eslint-disable-next-line require-atomic-updates
          s.error = '로그인은 막았지만 이미 로그인된 기기 로그아웃은 하지 못했습니다(1시간 안에 저절로 끊깁니다).';
        }
      }
      return;
    case 'password': {
      const p = tasks.password!;
      const value = p.mode === 'same' ? p.same || '' : tempPassword();
      await d.call('PATCH', u, { passwordProfile: { password: value, forceChangePasswordNextSignIn: !!p.force } }, undefined, W);
      pw[userId] = value;
      return;
    }
    case 'delete':
      try {
        await d.call('DELETE', u, undefined, undefined, W);
      } catch (e) {
        // 404: 응답만 끊겨 다시 보낸 요청이 '없음'을 받았을 수 있다. 지운 사용자 목록에 있으면 지운 것(되살리기 가능)
        if (st(e) !== 404) throw e;
        const gone = await d.call('GET', `/directory/deletedItems/${enc(userId)}?$select=id`).then(
          () => true,
          () => false
        );
        if (!gone) throw e;
      }
      return;
    default:
      return;
  }
}

/** 단계 순서: 사용 위치 → 라이선스 → 그룹 넣기 → 그룹 빼기 → 연락처·관리자 → 로그인 → 비밀번호 → 삭제 */
const ORDER: CStepKind[] = ['usage', 'licAdd', 'licRemove', 'groupAdd', 'groupRemove', 'contact', 'manager', 'signIn', 'password', 'delete'];

export interface ICApplyResult {
  run: ICRun;
  ok: number;
  failed: number;
  simulated: number;
  /** 바꾼 비밀번호(기록에는 남기지 않음) */
  passwords: { userId: string; name: string; upn: string; password: string }[];
  stoppedForRights?: boolean;
  /** 끝 기록을 저장하지 못함(화면에서 알림) */
  saveFailed?: boolean;
}

const strip = (s: ICStep): ICRunStep => {
  const out: ICRunStep & { state?: unknown; note?: unknown; script?: unknown } = { ...s };
  delete out.state;
  delete out.note;
  delete out.script;
  return out;
};

/**
 * 실행. 미리 본 계획에서 '함' 줄만. 호출 전에 ensureCenterScopes로 권한을 받고, 다시 읽은 값으로 만든 계획과 비교해 둔다.
 * 1) 기록 파일에 '하는 중'과 바꾸기 전 값을 먼저 저장(실패하면 아무것도 안 함) 2) 사람마다 단계 순서대로 3) 끝 기록
 * 한 사람 안에서 한 단계가 실패해도 다음 단계는 한다(단, 라이선스를 위한 사용 위치가 실패하면 라이선스 주기는 건너뜀).
 */
export async function applyCenterPlan(d: ICDeps, plan: ICPlan, tasks: ICTasks, opts: { off?: { [userId: string]: boolean }; summary: string; usageLocation?: string }): Promise<ICApplyResult> {
  await guardHistory(d);
  const rows = doRows(plan, opts.off);
  if (!rows.length) throw new Error('할 것이 없습니다.');
  if (plan.errors.length) throw new Error(plan.errors[0]);
  const list0 = runsOf(await d.loadHistory());
  const other = othersRunning(list0, d.me.mail, nowMs(d));
  if (other) throw new Error(busyText(other));
  const run: ICRun = {
    at: nowIso(d),
    by: d.me.name,
    byMail: d.me.mail,
    kind: 'change',
    summary: opts.summary,
    test: d.test || undefined,
    status: 'running',
    rows: rows.map((r) => ({
      userId: r.user.id,
      name: r.user.displayName,
      upn: r.user.userPrincipalName,
      steps: r.steps
        .filter((s) => s.state === 'do')
        .sort((a, b) => ORDER.indexOf(a.kind) - ORDER.indexOf(b.kind))
        .map(strip)
    }))
  };
  await startRun(d, run, '바꾸기 전 값을 기록하지 못해 아무것도 바꾸지 않았습니다.');
  const pw: { [userId: string]: string } = {};
  const total = run.rows.length;
  let done = 0;
  let rights = 0;
  let stopped = false;
  const saver = coalescedSaver(d, run);
  const midSave = saver.save;
  const anyOk = (): boolean => run.rows.some((r) => r.steps.some((s) => s.result === 'ok'));
  if (d.onProgress) d.onProgress(0, total);
  await pool(run.rows, d.parallel || 3, async (row) => {
    let usageFailed = false;
    for (const s of row.steps) {
      if (stopped) {
        s.result = 'fail';
        s.error = '권한 오류가 이어져 멈췄습니다(하지 않음).';
        continue;
      }
      if (d.test) {
        s.result = 'simulated';
        continue;
      }
      if (s.kind === 'licAdd' && usageFailed) {
        s.result = 'fail';
        s.error = '사용 위치를 넣지 못해 라이선스를 주지 않았습니다.';
        continue;
      }
      try {
        await doStep(d, row.userId, s, pw, tasks, opts.usageLocation || 'KR');
        s.result = 'ok';
        rights = 0;
      } catch (e) {
        s.result = 'fail';
        s.error = centerError(e, s.kind);
        if (s.kind === 'usage') usageFailed = true;
        if (st(e) === 403) {
          rights++;
          // eslint-disable-next-line require-atomic-updates
          if (rights >= 3 && !anyOk()) stopped = true;
        }
      }
    }
    done++;
    if (d.onProgress) d.onProgress(done, total);
    // 한 사람이 끝날 때마다 기록(저장 중이면 끝난 뒤 한 번 더). 창이 닫혀도 한 일까지는 되돌릴 수 있다
    if (done < total) midSave();
  });
  await saver.idle();
  const all = run.rows.reduce((a, r) => a.concat(r.steps), [] as ICRunStep[]);
  const count = (k: CResult): number => all.filter((s) => s.result === k).length;
  run.status = count('fail') === all.length ? 'failed' : 'done';
  // 마지막 저장이 안 되면 한 번 더. 그래도 안 되면 '하는 중' 기록이 남고, 되돌리기는 지금 값과 견주어 한다
  const saved = await saveTwice(d, run);
  // 바뀐 값이 들어가기까지 잠깐 걸릴 수 있어 확인은 화면에서 다시 읽을 때 한다
  const passwords = run.rows.filter((r) => pw[r.userId]).map((r) => ({ userId: r.userId, name: r.name, upn: r.upn, password: pw[r.userId] }));
  return { run, ok: count('ok'), failed: count('fail'), simulated: count('simulated'), passwords, stoppedForRights: stopped || undefined, saveFailed: !saved || undefined };
}

// ---------------------------------------------------------------- 되돌리기

export interface ICRollbackResult {
  run: ICRun;
  ok: number;
  failed: number;
  skipped: number;
  simulated: number;
  saveFailed?: boolean;
}

/** 응답이 끊긴 만들기 안내: 실제로 만들어졌을 수 있다 */
export const UNVERIFIED_CREATE = '응답이 끊겨 실제로 만들어졌는지 확인하지 못했습니다. 몇 분 뒤 계정 목록을 다시 읽어 이 주소의 계정이 있는지 확인해 주세요(있으면 비밀번호 초기화).';

/** '이미 있음' 오류(같은 주소·별칭) */
export const isAlreadyExists = (e: unknown): boolean => /already exist|same value|ObjectConflict/i.test(msgOf(e));

/**
 * 방금 만든(started 2분 전 이후) 같은 주소 계정 찾기. 만든 직후에는 복제 지연으로 안 보일 수 있어 몇 번 기다리며 다시 읽는다
 */
async function findCreated(d: ICDeps, upn: string, started: number): Promise<ICUser | undefined> {
  for (let n = 0; n < 4; n++) {
    await wait(d, 1500 * (n + 1));
    const u = await readUser(d, upn);
    if (u) return u.createdDateTime && Date.parse(u.createdDateTime) >= started - 2 * 60 * 1000 ? u : undefined;
  }
  return undefined;
}

async function readUser(d: ICDeps, id: string): Promise<ICUser | undefined> {
  try {
    return await d.call<ICUser>('GET', `/users/${enc(id)}?$select=${CUSER_SELECT}`);
  } catch {
    return undefined;
  }
}
async function readManager(d: ICDeps, id: string): Promise<IPersonRef | null | undefined> {
  try {
    const m = await d.call<{ id: string; displayName?: string }>('GET', `/users/${enc(id)}/manager?$select=id,displayName`);
    return m && m.id ? { id: m.id, name: m.displayName || '' } : null;
  } catch (e) {
    return st(e) === 404 ? null : undefined;
  }
}

interface IUndoOpts {
  deleteCreated: boolean;
  /** 결과가 안 적힌 단계(했는지 모름): 지금 값을 보고 판단 */
  maybe?: boolean;
  /** 이 계정을 막거나 지우면 안 되는 이유(내 계정·관리자 역할) */
  guard?: string;
  /** 지금 그룹(다시 넣을 그룹이 앱에서 바꾸면 안 되는 그룹인지) */
  groups?: { [id: string]: ICGroup };
}

async function hasLicense(d: ICDeps, id: string, sku: string): Promise<boolean | undefined> {
  const cur = await readUser(d, id);
  return cur ? (cur.assignedLicenses || []).some((l) => l.skuId === sku) : undefined;
}

async function undoStep(d: ICDeps, row: ICRunRow, s: ICRunStep, opts: IUndoOpts): Promise<void> {
  const u = `/users/${enc(row.userId)}`;
  const done = (k: CUndo, note?: string): void => {
    s.undo = k;
    s.undoNote = note;
  };
  // 그룹 만들기 기록: row.userId가 만든 그룹, 단계 ref가 회원
  const groupRow = row.steps.some((x) => x.kind === 'createGroup');
  if (opts.maybe && !row.userId) return done('none', '하기 전에 끊겼습니다.');
  switch (s.kind) {
    case 'usage':
      return done('none', '사용 위치는 그대로 둡니다.');
    case 'password':
      return done('none', '비밀번호는 되돌릴 수 없습니다.');
    case 'licAdd':
      if (opts.guard) return done('skipped', `${opts.guard} 라이선스를 회수하지 않습니다.`);
      if (opts.maybe && (await hasLicense(d, row.userId, s.ref || '')) === false) return done('none', '하기 전에 끊겼습니다.');
      await d.call('POST', `${u}/assignLicense`, { addLicenses: [], removeLicenses: [s.ref] }, undefined, W);
      return done('ok');
    case 'licRemove':
      if (opts.maybe && (await hasLicense(d, row.userId, s.ref || '')) === true) return done('none', '하기 전에 끊겼습니다.');
      await d.call('POST', `${u}/assignLicense`, { addLicenses: [{ skuId: s.ref, disabledPlans: s.disabledPlans || [] }], removeLicenses: [] }, undefined, W);
      return done('ok');
    case 'groupAdd': {
      const g = groupRow ? row.userId : s.ref || '';
      const m = groupRow ? s.ref || '' : row.userId;
      try {
        await d.call('DELETE', `/groups/${enc(g)}/members/${enc(m)}/$ref`, undefined, undefined, W);
      } catch (e) {
        if (st(e) !== 404) throw e;
        if (opts.maybe) return done('none', '하기 전에 끊겼습니다.');
      }
      return done('ok');
    }
    case 'groupRemove': {
      const gb = opts.groups ? groupBlockReason(opts.groups[s.ref || '']) : undefined;
      if (gb) return done('skipped', gb);
      try {
        await d.call('POST', `/groups/${enc(s.ref || '')}/members/$ref`, ref(row.userId), undefined, W);
      } catch (e) {
        if (!(st(e) === 400 && /already exist/i.test(msgOf(e)))) throw e;
        if (opts.maybe) return done('none', '하기 전에 끊겼습니다.');
      }
      return done('ok');
    }
    case 'contact': {
      const cur = await readUser(d, row.userId);
      if (!cur) return done('fail', '계정을 읽지 못했습니다.');
      const now = contactOf(cur);
      const back: Partial<ContactValues> = {};
      const changed: string[] = [];
      (Object.keys(s.contactAfter || {}) as ContactField[]).forEach((f) => {
        const after = String((s.contactAfter || {})[f] || '');
        const before = String((s.contactBefore || {})[f] || '');
        if (now[f] === after) {
          if (now[f] !== before) back[f] = before;
        } else if (now[f] !== before) changed.push(CONTACT_LABEL[f]);
      });
      if (!Object.keys(back).length) return done(changed.length ? 'skipped' : 'none', changed.length ? `그사이 ${changed.join('·')}을(를) 누가 다시 바꿔 두었습니다(덮어쓰지 않음).` : '이미 바꾸기 전 값입니다.');
      await d.call('PATCH', u, contactBody(back, s.phonesBefore), undefined, W);
      return done('ok', changed.length ? `${changed.join('·')}은(는) 그사이 누가 다시 바꿔 두어 그대로 두었습니다.` : undefined);
    }
    case 'manager': {
      if (s.managerBefore === undefined) return done('skipped', '바꾸기 전 관리자를 모르는 기록이라 되돌리지 않습니다.');
      const cur = await readManager(d, row.userId);
      if (cur === undefined) return done('fail', '지금 관리자를 읽지 못했습니다.');
      const curId = cur ? cur.id : '';
      const afterId = s.managerAfter ? s.managerAfter.id : '';
      const beforeId = s.managerBefore ? s.managerBefore.id : '';
      if (curId === beforeId) return done('none', '이미 바꾸기 전 관리자입니다.');
      if (curId !== afterId) return done('skipped', '그사이 누가 관리자를 다시 바꿔 두었습니다(덮어쓰지 않음).');
      if (s.managerBefore) await d.call('PUT', `${u}/manager/$ref`, ref(s.managerBefore.id), undefined, W);
      else await d.call('DELETE', `${u}/manager/$ref`, undefined, undefined, W);
      return done('ok');
    }
    case 'signIn': {
      const cur = await readUser(d, row.userId);
      if (!cur) return done('fail', '계정을 읽지 못했습니다.');
      const now = cur.accountEnabled !== false;
      if (now === !!s.enabledBefore) return done('none', '이미 바꾸기 전 상태입니다.');
      if (now !== !!s.enabledAfter) return done('skipped', '그사이 누가 다시 바꿔 두었습니다.');
      if (!s.enabledBefore && opts.guard) return done('skipped', `${opts.guard} 로그인을 다시 막지 않습니다.`);
      await d.call('PATCH', u, { accountEnabled: !!s.enabledBefore }, undefined, W);
      return done('ok');
    }
    case 'delete':
      try {
        await d.call('POST', `/directory/deletedItems/${enc(row.userId)}/restore`, undefined, undefined, W);
      } catch (e) {
        if (st(e) === 404 && opts.maybe && (await readUser(d, row.userId))) return done('none', '지우기 전에 끊겼습니다.');
        if (st(e) === 404) return done('fail', '지운 항목에서 찾지 못했습니다(30일이 지났거나 이미 되살림).');
        throw e;
      }
      return done('ok', '계정을 되살렸습니다. 라이선스·그룹이 돌아오기까지 몇 분 걸릴 수 있습니다.');
    case 'deleteGroup':
      // Microsoft 365 그룹만 30일 안에 되살릴 수 있다(보안 그룹은 지우면 바로 사라짐)
      if (s.ref !== 'm365') return done('none', '보안 그룹은 지우면 되살릴 수 없습니다.');
      try {
        await d.call('POST', `/directory/deletedItems/${enc(row.userId)}/restore`, undefined, undefined, W);
      } catch (e) {
        if (st(e) === 404 && opts.maybe) return done('none', '지우기 전에 끊겼습니다.');
        if (st(e) === 404) {
          // 지운 그룹 목록에서 먼저 되살렸을 수 있다
          const live = await d.call('GET', `/groups/${enc(row.userId)}?$select=id`).then(() => true, () => false);
          return live ? done('none', '이미 되살아 있습니다.') : done('fail', '지운 항목에서 찾지 못했습니다(30일이 지났거나 이미 되살림).');
        }
        throw e;
      }
      return done('ok', '그룹을 되살렸습니다. 회원·팀·사이트가 돌아오기까지 몇 분~하루 걸릴 수 있습니다.');
    case 'createUser':
    case 'createGroup':
      if (!opts.deleteCreated) return done('none', '만든 것은 그대로 둡니다.');
      if (s.kind === 'createUser' && opts.guard) return done('skipped', `${opts.guard} 지우지 않습니다.`);
      try {
        await d.call('DELETE', s.kind === 'createUser' ? u : `/groups/${enc(row.userId)}`, undefined, undefined, W);
      } catch (e) {
        if (st(e) !== 404) throw e;
      }
      return done('ok', s.kind === 'createUser' ? '만든 계정을 지웠습니다(30일 안에 되살릴 수 있음).' : '만든 그룹을 지웠습니다.');
    default:
      return done('none');
  }
}

/**
 * 되돌리기: 한 사람 안에서는 거꾸로(빼기 → 넣기 순). 그사이 누가 다시 바꾼 값은 덮어쓰지 않는다.
 * 만들기 기록은 deleteCreated일 때만 만든 계정·그룹을 지운다(그 안의 라이선스·그룹은 함께 사라짐).
 */
export async function rollbackCenterRun(
  d: ICDeps,
  at: string,
  opts: { deleteCreated: boolean; roles?: { [userId: string]: string[] }; groups?: { [id: string]: ICGroup } } = { deleteCreated: false }
): Promise<ICRollbackResult> {
  await guardHistory(d);
  const list = runsOf(await d.loadHistory());
  const other = othersRunning(list, d.me.mail, nowMs(d));
  if (other) throw new Error(busyText(other));
  const found = list.find((r) => r.at === at);
  if (!found) throw new Error('되돌릴 기록을 찾지 못했습니다. 화면을 새로 고쳐 주세요.');
  if (found.rolledBackAt) throw new Error(`이미 ${found.rolledBackBy || ''} 선생님이 되돌린 기록입니다.`);
  if (d.test && !found.test) throw new Error('테스트 주소에서는 실제 기록을 되돌리지 않습니다.');
  if (found.status === 'running' && nowMs(d) - Date.parse(found.at) < CENTER_LOCK_MS)
    throw new Error('아직 진행 중일 수 있는 작업입니다(다른 창에서 하는 중일 수 있음). 끝난 뒤나 30분 뒤에 되돌려 주세요.');
  if (found.kind !== 'change' && found.kind !== 'deleteGroup' && !opts.deleteCreated) throw new Error("만들기 기록은 '만든 것 지우기'를 골라야 되돌릴 수 있습니다.");
  let run: ICRun = JSON.parse(JSON.stringify(found));
  // 되돌리기 시작 기록: 최신 기록을 다시 읽어(판을 보고) 그 기록이 아직 되돌릴 수 있을 때만 '되돌리는 중'으로 바꾼다.
  // 처음 읽은 목록을 그대로 쓰면 그사이 끝난 다른 실행의 끝 상태나 다른 분의 되돌리기 시작이 사라진다
  const startedAt = nowIso(d);
  try {
    await changeHistory(d, (latest) => {
      const other2 = othersRunning(latest, d.me.mail, nowMs(d));
      if (other2) throw busyError(busyText(other2));
      const cur = latest.find((r) => r.at === at);
      if (!cur) throw busyError('되돌릴 기록을 찾지 못했습니다(그사이 기록이 정리되었을 수 있음). 화면을 새로 고쳐 주세요.');
      if (cur.rolledBackAt) throw busyError(`이미 ${cur.rolledBackBy || ''} 선생님이 되돌린 기록입니다.`);
      run = JSON.parse(JSON.stringify(cur));
      run.rollingBack = true;
      run.rollStartedAt = startedAt;
      run.rollBy = d.me.mail;
      return latest.map((r) => (r.at === at ? JSON.parse(JSON.stringify(run)) : r));
    });
  } catch (e) {
    if (isBusy(e)) throw new Error((e as Error).message);
    throw new Error(`되돌리기 시작을 기록하지 못해 아무것도 바꾸지 않았습니다. ${friendlyError(e)}`);
  }
  const total = run.rows.length;
  let done = 0;
  const touched: ICRunStep[] = [];
  if (d.onProgress) d.onProgress(0, total);
  await pool(run.rows, d.parallel || 3, async (row) => {
    const created = row.steps.find((s) => s.kind === 'createUser' || s.kind === 'createGroup');
    const steps = created && opts.deleteCreated ? [created] : row.steps.slice().reverse();
    const roles = (opts.roles && opts.roles[row.userId]) || [];
    const guard = row.userId && row.userId === d.me.id ? '내 계정이라' : roles.length ? `관리자 역할(${roles.join(', ')})이 있는 계정이라` : undefined;
    for (const s of steps) {
      const maybe = maybeDone(run, s, nowMs(d));
      if (s.result !== 'ok' && s.result !== 'simulated' && !maybe) continue;
      if (s.undo === 'ok' || s.undo === 'simulated' || (maybe && s.undo === 'none')) continue;
      touched.push(s);
      if (s.result === 'simulated' || run.test || d.test) {
        s.undo = 'simulated';
        continue;
      }
      try {
        await undoStep(d, row, s, { deleteCreated: opts.deleteCreated, maybe, guard, groups: opts.groups });
      } catch (e) {
        s.undo = 'fail';
        s.undoNote = centerError(e, s.kind);
      }
    }
    done++;
    if (d.onProgress) d.onProgress(done, total);
  });
  const c = (k: CUndo): number => touched.filter((s) => s.undo === k).length;
  delete run.rollingBack;
  delete run.rollStartedAt;
  delete run.rollBy;
  // 했는지 모르는 단계를 다 정리했을 때만 '끝남'으로(실패가 남으면 다음에 다시 견주어 되돌릴 수 있게)
  if (run.status === 'running' && !touched.some((s) => !s.result && s.undo === 'fail')) run.status = 'done';
  // 실패·건너뜀이 있으면 다시 되돌릴 수 있게 '되돌림' 표시를 하지 않는다
  if (!c('fail') && !c('skipped')) {
    run.rolledBackAt = nowIso(d);
    run.rolledBackBy = d.me.name;
  }
  // 되돌리는 사이 다른 기록이 더해졌을 수 있어 다시 읽어 이 기록만 바꾼다
  const saved = await saveTwice(d, run);
  return { run, ok: c('ok'), failed: c('fail'), skipped: c('skipped'), simulated: c('simulated'), saveFailed: !saved || undefined };
}

// ---------------------------------------------------------------- 계정 만들기

export interface INewUser {
  /** 표시 이름(비우면 성+이름) */
  name: string;
  /** 계정 주소 @ 앞부분 */
  local: string;
  department?: string;
  jobTitle?: string;
  /** 성·이름(성 빼고)·사무실·사무실 전화(1.93.0) */
  surname?: string;
  givenName?: string;
  officeLocation?: string;
  businessPhones?: string;
}

/** 표시 이름: 적은 값, 없으면 성+이름 */
export const newUserDisplay = (n: Pick<INewUser, 'name' | 'surname' | 'givenName'>): string => {
  const s = String(n.surname || '').trim();
  const g = String(n.givenName || '').trim();
  // 한글 이름은 붙여 쓰고(홍길동), 영문 등은 이름 성 순서로 띄움(John Smith)
  return String(n.name || '').trim() || (/^[가-힣]*$/.test(s + g) ? `${s}${g}` : [g, s].filter((x) => !!x).join(' '));
};
export interface INewUserOpts {
  domain: string;
  licenses: string[];
  groups: string[];
  manager?: IPersonRef;
  password: { mode: 'random' | 'same'; same?: string; force: boolean };
  usageLocation?: string;
  /** 학적변동 계정 탭에서 만든다(검사는 같음) */
  student?: boolean;
  /**
   * 아직 그 도메인을 쓰는 계정이 없는 새 도메인으로 처음 만든다는 것을 관리자가 확인했다(R2C-21).
   * 실행기로 대신 만들 때 실행기가 이 확인이 있어야 새 도메인을 받는다
   */
  newDomain?: boolean;
}

export const LOCAL_RE = /^[a-z0-9](?:[a-z0-9._-]{0,62}[a-z0-9])?$/i;

/** 만들 계정 검사(사람마다 문제 목록) */
export function newUserProblems(
  list: INewUser[],
  o: INewUserOpts,
  users: ICUser[],
  skus: ISaSku[],
  groups?: { [id: string]: ICGroup }
): { [i: number]: string[] } & { all: string[] } {
  const out = { all: [] as string[] } as { [i: number]: string[] } & { all: string[] };
  const taken: { [k: string]: boolean } = {};
  users.forEach((u) => {
    taken[lower(u.userPrincipalName)] = true;
    if (u.mail) taken[lower(u.mail)] = true;
    (u.proxyAddresses || []).forEach((p) => (taken[lower(p.replace(/^smtp:/i, ''))] = true));
  });
  const domain = lower(o.domain);
  if (!/^[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(domain)) out.all.push('계정 도메인을 골라 주세요.');
  if (!list.length) out.all.push('만들 계정을 한 명 이상 적어 주세요.');
  if (o.password.mode === 'same') {
    const p = checkPassword(o.password.same || '');
    if (p) out.all.push(p);
    if (!o.password.force && list.length > 1) out.all.push("여러 명에게 같은 비밀번호를 줄 때는 '첫 로그인 때 바꾸기'를 꼭 켜 주세요(서로의 계정에 들어갈 수 있음).");
  }
  if (groups)
    o.groups.forEach((gid) => {
      const g = groups[gid];
      const why = groupBlockReason(g) || (g && isMailOnlyGroup(g) ? `'${g.displayName}'은(는) 메일 그룹이라 앱에서 넣을 수 없습니다. 만든 뒤 계정 바꾸기 탭의 PowerShell 명령으로 넣어 주세요.` : undefined);
      if (why) out.all.push(why);
    });
  o.licenses.forEach((id) => {
    const s = skuOf(skus, id);
    if (!s) out.all.push('학교에 없는 라이선스를 골랐습니다.');
    else if (skuLeft(s) < list.length) out.all.push(`'${skuName(s)}' 라이선스가 ${skuLeft(s)}개만 남아 ${list.length}명에게 줄 수 없습니다.`);
  });
  const seen: { [k: string]: number } = {};
  list.forEach((n, i) => {
    const p: string[] = [];
    const name = newUserDisplay(n);
    const local = lower(n.local);
    if (!name) p.push('표시 이름(또는 성·이름)을 적어 주세요.');
    if (name.length > 256) p.push('표시 이름이 너무 깁니다.');
    if (String(n.surname || '').trim().length > 64) p.push('성이 너무 깁니다.');
    if (String(n.givenName || '').trim().length > 64) p.push('이름이 너무 깁니다.');
    if (String(n.officeLocation || '').length > CONTACT_MAX.officeLocation) p.push('사무실이 너무 깁니다.');
    if (String(n.businessPhones || '').length > CONTACT_MAX.businessPhones) p.push('사무실 전화가 너무 깁니다.');
    if (!local) p.push('계정 주소(@ 앞)를 적어 주세요.');
    else if (!LOCAL_RE.test(local)) p.push('계정 주소는 영문·숫자·. _ - 만 쓸 수 있고, 맨 앞·뒤는 영문·숫자여야 합니다.');
    else if (taken[`${local}@${domain}`]) p.push(`${local}@${domain}은(는) 이미 있는 주소입니다.`);
    else if (seen[local] !== undefined) p.push(`${seen[local] + 1}번째 줄과 주소가 같습니다.`);
    if (String(n.department || '').length > CONTACT_MAX.department) p.push('부서가 너무 깁니다.');
    if (String(n.jobTitle || '').length > CONTACT_MAX.jobTitle) p.push('직책이 너무 깁니다.');
    if (o.password.mode === 'same' && local.length >= 3 && lower(o.password.same).indexOf(local) >= 0) p.push('비밀번호에 계정 이름이 들어 있습니다.');
    if (local) seen[local] = i;
    if (p.length) out[i] = p;
  });
  return out;
}

/** 계정 만들기 요청 본문 */
export function newUserBody(n: INewUser, o: INewUserOpts, password: string): Record<string, unknown> {
  const local = lower(n.local);
  const b: Record<string, unknown> = {
    accountEnabled: true,
    displayName: newUserDisplay(n),
    mailNickname: local.replace(/[^a-z0-9._-]/g, ''),
    userPrincipalName: `${local}@${lower(o.domain)}`,
    usageLocation: o.usageLocation || 'KR',
    // 연락처의 '국가 또는 지역'(1.96.0): 사용 위치가 대한민국이면 함께
    ...(String(o.usageLocation || 'KR').toUpperCase() === 'KR' ? { country: '대한민국' } : {}),
    passwordProfile: { password, forceChangePasswordNextSignIn: !!o.password.force }
  };
  if (n.department && n.department.trim()) b.department = n.department.trim();
  if (n.jobTitle && n.jobTitle.trim()) b.jobTitle = n.jobTitle.trim();
  if (n.surname && n.surname.trim()) b.surname = n.surname.trim();
  if (n.givenName && n.givenName.trim()) b.givenName = n.givenName.trim();
  if (n.officeLocation && n.officeLocation.trim()) b.officeLocation = n.officeLocation.trim();
  if (n.businessPhones && n.businessPhones.trim()) b.businessPhones = [n.businessPhones.trim()];
  return b;
}

/**
 * 계정 만들기: 사람마다 만들기 → 라이선스 → 그룹 → 관리자.
 * 만들기 응답이 끊기면(같은 주소 계정이 방금 생겼는지) 다시 읽어 이어 간다.
 */
export async function createCenterUsers(
  d: ICDeps,
  list: INewUser[],
  o: INewUserOpts,
  names: { groups: { [id: string]: ICGroup }; skus: ISaSku[] }
): Promise<ICApplyResult> {
  if (!list.length) throw new Error('만들 계정이 없습니다.');
  await guardHistory(d);
  const list0 = runsOf(await d.loadHistory());
  const other = othersRunning(list0, d.me.mail, nowMs(d));
  if (other) throw new Error(busyText(other));
  const domain = lower(o.domain);
  const run: ICRun = {
    at: nowIso(d),
    by: d.me.name,
    byMail: d.me.mail,
    kind: 'createUser',
    summary: `계정 만들기 ${list.length}명`,
    test: d.test || undefined,
    status: 'running',
    rows: list.map((n) => ({
      userId: '',
      name: newUserDisplay(n),
      upn: `${lower(n.local)}@${domain}`,
      steps: ([{ kind: 'createUser', label: '계정 만들기', after: `${lower(n.local)}@${domain}` }] as ICRunStep[])
        .concat(o.licenses.map((id) => ({ kind: 'licAdd' as CStepKind, ref: id, label: `라이선스 주기 · ${skuTitle(names.skus, id)}` })))
        .concat(o.groups.map((g) => ({ kind: 'groupAdd' as CStepKind, ref: g, label: `그룹 넣기 · ${names.groups[g] ? names.groups[g].displayName : '?'}` })))
        .concat(o.manager ? [{ kind: 'manager' as CStepKind, label: '관리자(상사)', after: o.manager.name, managerBefore: null, managerAfter: o.manager }] : [])
    }))
  };
  await startRun(d, run, '기록을 남기지 못해 아무것도 만들지 않았습니다.');
  const pw: { [upn: string]: string } = {};
  let done = 0;
  let rights = 0;
  let stopped = false;
  const started = nowMs(d);
  const saver = coalescedSaver(d, run);
  if (d.onProgress) d.onProgress(0, run.rows.length);
  // 만들기는 한 명씩(같은 주소 겹침·요청 과다 방지)
  for (let i = 0; i < run.rows.length; i++) {
    const row = run.rows[i];
    const n = list[i];
    const password = o.password.mode === 'same' ? o.password.same || '' : tempPassword();
    for (const s of row.steps) {
      if (d.test) {
        s.result = 'simulated';
        continue;
      }
      if (stopped) {
        s.result = 'fail';
        s.error = '권한 오류가 이어져 멈췄습니다(하지 않음).';
        continue;
      }
      if (s.kind !== 'createUser' && !row.userId) {
        s.result = 'fail';
        s.error = '계정을 만들지 못해 하지 않았습니다.';
        continue;
      }
      try {
        if (s.kind === 'createUser') {
          try {
            const made = await d.call<ICUser>('POST', '/users', newUserBody(n, o, password), o.newDomain ? { [NEW_DOMAIN_HEADER]: domain } : undefined, W);
            row.userId = made.id;
          } catch (e) {
            // 응답만 끊겼거나(네트워크·5xx) 다시 보낸 요청이 '이미 있음'(400·409)을 받았을 수 있다:
            // 이번 실행이 시작된 뒤 만들어진 같은 주소 계정이면 내가 만든 것으로 보고 이어 간다
            const code = st(e);
            if (code && code >= 400 && code < 500 && !(isAlreadyExists(e) && (code === 400 || code === 409))) throw e;
            const u = await findCreated(d, row.upn, started);
            if (!u) {
              // 응답이 끊긴 만들기는 실제로 만들어졌을 수 있다(복제 지연으로 아직 안 보임): 실패로만 두지 않고 확인을 부탁한다
              if (!code || code >= 500) throw Object.assign(e as object, { unverified: true });
              throw e;
            }
            row.userId = u.id;
          }
          pw[row.upn] = password;
          s.result = 'ok';
          rights = 0;
          // 새 계정이 다른 곳(라이선스·그룹)에 보이기까지 잠깐 걸린다
          if (row.steps.length > 1) await wait(d, 1500);
          continue;
        }
        let tries = 0;
        for (;;) {
          try {
            await doStep(d, row.userId, s, {}, emptyTasks(), o.usageLocation || 'KR');
            break;
          } catch (e) {
            // 새 계정을 아직 못 찾는(404) 경우 몇 번 기다렸다 다시
            if (st(e) === 404 && tries < 3) {
              tries++;
              await wait(d, 2000 * tries);
              continue;
            }
            throw e;
          }
        }
        s.result = 'ok';
      } catch (e) {
        s.result = 'fail';
        s.error = centerError(e, s.kind) + ((e as { unverified?: boolean }).unverified ? ` ${UNVERIFIED_CREATE}` : '');
        // 처음부터 만들기가 권한 오류(403)로 3번 이어지면 나머지는 하지 않는다
        if (s.kind === 'createUser' && st(e) === 403 && ++rights >= 3 && !run.rows.some((r) => r.steps[0].result === 'ok')) stopped = true;
      }
    }
    done++;
    if (d.onProgress) d.onProgress(done, run.rows.length);
    // 한 명마다 기록(만든 계정 id를 잃지 않게)
    if (done < run.rows.length) saver.save();
  }
  await saver.idle();
  const all = run.rows.reduce((a, r) => a.concat(r.steps), [] as ICRunStep[]);
  const count = (k: CResult): number => all.filter((s) => s.result === k).length;
  run.status = run.rows.every((r) => r.steps[0].result === 'fail') ? 'failed' : 'done';
  const saved = await saveTwice(d, run);
  const passwords = run.rows.filter((r) => pw[r.upn] && (r.steps[0].result === 'ok' || r.steps[0].result === 'simulated')).map((r) => ({ userId: r.userId, name: r.name, upn: r.upn, password: pw[r.upn] }));
  return { run, ok: count('ok'), failed: count('fail'), simulated: count('simulated'), passwords, stoppedForRights: stopped || undefined, saveFailed: !saved || undefined };
}

// ---------------------------------------------------------------- 그룹 만들기

export type NewGroupKind = 'security' | 'm365' | 'distribution' | 'mailSecurity';
export const GROUP_KIND_TEXT: Record<NewGroupKind, string> = {
  security: '보안 그룹(권한·라이선스·앱 대상 묶음, 메일 없음)',
  m365: 'Microsoft 365 그룹(공유 메일함·일정·파일, 나중에 Teams 팀으로 만들 수 있음)',
  distribution: '메일 그룹(배포 목록, 메일 보내기용) — 메일 그룹 자동 실행기로 만들기',
  mailSecurity: '메일 사용 보안 그룹 — 메일 그룹 자동 실행기로 만들기'
};
export interface INewGroup {
  kind: NewGroupKind;
  name: string;
  /** 메일 주소 @ 앞(M365·메일 그룹) */
  alias: string;
  description?: string;
  /** M365 그룹: 비공개(초대된 사람만) */
  privateGroup?: boolean;
}

export function newGroupProblems(g: INewGroup, groups: ICGroup[], users: ICUser[]): string[] {
  const p: string[] = [];
  const name = String(g.name || '').trim();
  if (!name) p.push('그룹 이름을 적어 주세요.');
  if (name.length > 256) p.push('그룹 이름이 너무 깁니다(256자까지).');
  if (groups.some((x) => lower(x.displayName) === lower(name))) p.push(`'${name}' 이름의 그룹이 이미 있습니다(같은 이름은 헷갈려 막습니다).`);
  const alias = lower(g.alias);
  if (g.kind !== 'security') {
    if (!alias) p.push('메일 주소(@ 앞)를 적어 주세요.');
    else if (!/^[a-z0-9](?:[a-z0-9._-]{0,62}[a-z0-9])?$/.test(alias)) p.push('메일 주소는 영문·숫자·. _ - 만 쓸 수 있고, 맨 앞·뒤는 영문·숫자여야 합니다.');
    else {
      const at = (m?: string | null): string => lower(m).split('@')[0];
      if (groups.some((x) => at(x.mail) === alias) || users.some((u) => at(u.mail) === alias || at(u.userPrincipalName) === alias)) p.push(`'${alias}' 메일 주소를 이미 쓰는 계정이나 그룹이 있습니다.`);
    }
  }
  if (String(g.description || '').length > 1024) p.push('설명이 너무 깁니다.');
  // 메일 그룹은 Exchange 이름 규칙(64자, 일부 기호 금지)
  if ((g.kind === 'distribution' || g.kind === 'mailSecurity') && name) {
    if (name.length > 64) p.push('메일 그룹 이름은 64자까지입니다.');
    if (/[<>;|`"\\*?]/.test(name)) p.push('메일 그룹 이름에는 < > ; | ` " \\ * ? 를 쓸 수 없습니다.');
    if (RESERVED_ALIASES.indexOf(alias) >= 0) p.push(`'${alias}'은 관리용으로 남겨 둔 주소라 만들 수 없습니다.`);
  }
  return p;
}

/** 앱 안에서 만들 수 없는 메일 그룹 명령(Exchange Online PowerShell) */
export function newGroupScript(g: INewGroup, memberUpns: string[], ownerUpn: string): string {
  const type = g.kind === 'mailSecurity' ? 'Security' : 'Distribution';
  const lines = [
    'Connect-ExchangeOnline',
    `New-DistributionGroup -Name ${psq(g.name.trim())} -Alias ${psq(lower(g.alias))} -Type ${type} -ManagedBy ${psq(ownerUpn)}${g.description ? ` -Notes ${psq(g.description)}` : ''}${memberUpns.length ? ` -Members ${memberUpns.map(psq).join(',')}` : ''}`
  ];
  return lines.join('\n');
}

/** 그룹 만들기(보안·M365). 소유자는 나, 회원은 고른 대상 */
export async function createCenterGroup(d: ICDeps, g: INewGroup, members: { id: string; name: string; upn: string }[]): Promise<ICApplyResult & { groupId?: string }> {
  if (g.kind !== 'security' && g.kind !== 'm365') throw new Error('메일 그룹은 앱에서 만들 수 없습니다. PowerShell 명령을 복사해 써 주세요.');
  await guardHistory(d);
  const list0 = runsOf(await d.loadHistory());
  const other = othersRunning(list0, d.me.mail, nowMs(d));
  if (other) throw new Error(busyText(other));
  const name = g.name.trim();
  const alias = lower(g.alias) || `grp${nowMs(d).toString(36)}`;
  const row: ICRunRow = {
    userId: '',
    name,
    upn: g.kind === 'm365' ? alias : '',
    steps: ([{ kind: 'createGroup', label: `그룹 만들기 · ${g.kind === 'm365' ? 'Microsoft 365 그룹' : '보안 그룹'}`, after: name }] as ICRunStep[]).concat(
      members.map((m) => ({ kind: 'groupAdd' as CStepKind, ref: m.id, label: `회원 넣기 · ${m.name}`, after: m.upn }))
    )
  };
  const run: ICRun = { at: nowIso(d), by: d.me.name, byMail: d.me.mail, kind: 'createGroup', summary: `그룹 만들기 · ${name}`, test: d.test || undefined, status: 'running', rows: [row] };
  await startRun(d, run, '기록을 남기지 못해 아무것도 만들지 않았습니다.');
  if (d.test) {
    row.steps.forEach((s) => (s.result = 'simulated'));
  } else {
    const body: Record<string, unknown> =
      g.kind === 'm365'
        ? { displayName: name, mailNickname: alias, mailEnabled: true, securityEnabled: false, groupTypes: ['Unified'], visibility: g.privateGroup === false ? 'Public' : 'Private' }
        : { displayName: name, mailNickname: alias.replace(/[^a-z0-9._-]/g, '') || 'group', mailEnabled: false, securityEnabled: true, groupTypes: [] };
    if (g.description && g.description.trim()) body.description = g.description.trim();
    body['owners@odata.bind'] = [`https://graph.microsoft.com/v1.0/users/${d.me.id}`];
    const started = nowMs(d);
    const first = row.steps[0];
    try {
      try {
        const made = await d.call<{ id: string }>('POST', '/groups', body, undefined, W);
        // eslint-disable-next-line require-atomic-updates
        row.userId = made.id;
      } catch (e) {
        const code = st(e);
        // 다시 보낸 요청이 '이미 있음'을 받았거나 응답만 끊겼을 수 있다: 방금 생긴 그룹을 고유한 메일 별칭(mailNickname)으로 찾는다.
        // 표시 이름은 같은 이름 그룹이 여럿일 수 있어 쓰지 않고, 이번 실행이 시작된 뒤 만든 것만 받는다(복제 지연으로 몇 번 다시 봄)
        if (code && code >= 400 && code < 500 && !(isAlreadyExists(e) && (code === 400 || code === 409))) throw e;
        const nick = String(body.mailNickname || '');
        let hit: { id: string; createdDateTime?: string } | undefined;
        for (let n = 0; n < 4 && !hit; n++) {
          await wait(d, 2000 * (n + 1));
          const found = await d
            .call<{ value: { id: string; createdDateTime?: string }[] }>('GET', `/groups?$filter=${enc(`mailNickname eq '${nick.replace(/'/g, "''")}'`)}&$select=id,createdDateTime`)
            .catch(() => ({ value: [] as { id: string; createdDateTime?: string }[] }));
          const mine = (found.value || []).filter((x) => x.createdDateTime && Date.parse(x.createdDateTime) >= started - 2 * 60 * 1000);
          if (mine.length === 1) hit = mine[0];
          else if (mine.length > 1) break;
        }
        if (!hit) throw !code || code >= 500 ? Object.assign(e as object, { unverified: true }) : e;
        // eslint-disable-next-line require-atomic-updates
        row.userId = hit.id;
      }
      first.result = 'ok';
    } catch (e) {
      first.result = 'fail';
      first.error = centerError(e, 'createGroup') + ((e as { unverified?: boolean }).unverified ? ' 응답이 끊겨 실제로 만들어졌는지 확인하지 못했습니다. 몇 분 뒤 그룹 목록에서 이 이름의 그룹이 있는지 확인해 주세요.' : '');
    }
    if (row.userId) {
      // 만든 그룹 id를 먼저 기록(회원 넣는 중 끊겨도 그룹을 찾아 지울 수 있게)
      await saveRunMerged(d, run).catch(() => undefined);
      await wait(d, 1500);
      await pool(row.steps.slice(1), d.parallel || 3, async (s) => {
        let tries = 0;
        for (;;) {
          try {
            await d.call('POST', `/groups/${enc(row.userId)}/members/$ref`, ref(s.ref || ''), undefined, W);
            // eslint-disable-next-line require-atomic-updates
            s.result = 'ok';
            return;
          } catch (e) {
            if (st(e) === 400 && /already exist/i.test(msgOf(e))) {
              s.result = 'ok';
              return;
            }
            if (st(e) === 404 && tries < 3) {
              tries++;
              await wait(d, 2000 * tries);
              continue;
            }
            s.result = 'fail';
            s.error = centerError(e, 'groupAdd');
            return;
          }
        }
      });
    } else
      row.steps.slice(1).forEach((s) => {
        s.result = 'fail';
        s.error = '그룹을 만들지 못해 하지 않았습니다.';
      });
  }
  const count = (k: CResult): number => row.steps.filter((s) => s.result === k).length;
  run.status = row.steps[0].result === 'fail' ? 'failed' : 'done';
  const saved = await saveTwice(d, run);
  return { run, ok: count('ok'), failed: count('fail'), simulated: count('simulated'), passwords: [], saveFailed: !saved || undefined, groupId: row.userId || undefined };
}

// ---------------------------------------------------------------- 그룹 지우기(1.97.3)

export type DelGroupKind = 'm365' | 'mail' | 'security';
/** 지울 그룹 종류: Microsoft 365 그룹(30일 안 되살림) · 메일 그룹(실행기, 되살릴 수 없음) · 보안 그룹(Graph, 되살릴 수 없음) */
export function delGroupKind(g: ICGroup): DelGroupKind {
  if ((g.groupTypes || []).indexOf('Unified') >= 0) return 'm365';
  return isMailOnlyGroup(g) ? 'mail' : 'security';
}
export const DEL_KIND_TEXT: Record<DelGroupKind, string> = {
  m365: 'Microsoft 365 그룹',
  mail: '메일 그룹',
  security: '보안 그룹'
};

export interface IDelGroupInfo {
  members?: number;
  owners?: string[];
  siteUrl?: string;
}

/**
 * 지우기 전 검사. block = 여기서 지우지 않음, warns = 확인 창에 보일 안내, strong = 한 번 더 체크해야 하는 경고.
 */
export function deleteGroupCheck(
  g: ICGroup | undefined,
  info: IDelGroupInfo = {},
  isClass?: (g: ICGroup) => boolean,
  /** 앱 설정이 쓰는 그룹(선생님 명단 그룹 등): 이 그룹이면 그 까닭(지우지 않음) */
  appUse?: (g: ICGroup) => string | undefined
): { block?: string; warns: string[]; strong: string[]; restorable: boolean } {
  const warns: string[] = [];
  const strong: string[] = [];
  if (!g) return { block: '그룹을 찾지 못했습니다(그사이 지워졌을 수 있음).', warns, strong, restorable: false };
  if (g.onPremisesSyncEnabled) return { block: `'${g.displayName}'은 학교 서버(온-프레미스)에서 동기화된 그룹이라 여기서 지울 수 없습니다. 학교 서버에서 지워 주세요.`, warns, strong, restorable: false };
  if (g.isAssignableToRole) return { block: `'${g.displayName}'은 관리자 역할을 줄 수 있는 그룹이라 앱에서 지우지 않습니다. Microsoft Entra 관리 센터에서 지워 주세요.`, warns, strong, restorable: false };
  const use = appUse && appUse(g);
  if (use) return { block: `'${g.displayName}'은 이 앱이 ${use}(으)로 쓰는 그룹이라 여기서 지우지 않습니다. 앱 설정에서 다른 그룹으로 바꾼 뒤 지워 주세요.`, warns, strong, restorable: false };
  const kind = delGroupKind(g);
  if (kind === 'mail' && !g.mail) return { block: `'${g.displayName}'은 메일 주소를 읽지 못해 지울 수 없습니다.`, warns, strong, restorable: false };
  const lic = (g.assignedLicenses || []).length;
  if (lic)
    strong.push(`이 그룹으로 라이선스 ${lic}개를 주고 있습니다(회원 ${info.members !== undefined ? `${info.members}명` : '?'}). 이 그룹으로만 라이선스를 받는 회원은 지운 뒤 메일·Teams·OneDrive를 못 씁니다.`);
  if (isClass && isClass(g)) strong.push('학생 반 그룹입니다. 반 메일·학생 계정 화면·학적변동 계정이 이 그룹을 씁니다.');
  if (isTeamGroup(g)) warns.push('연결된 Teams 팀(채널·대화·파일)도 함께 지워집니다.');
  if (kind === 'm365') warns.push(`SharePoint 사이트${info.siteUrl ? `(${info.siteUrl})` : ''}·그룹 메일함·일정·플래너도 함께 지워집니다. Microsoft 365 그룹은 30일 안에 되살릴 수 있습니다.`);
  else if (kind === 'mail') warns.push('메일 그룹은 Azure 실행기로 지웁니다. 지우면 되살릴 수 없습니다(같은 주소로 새로 만들어 회원을 다시 넣어야 함).');
  else warns.push('보안 그룹은 지우면 되살릴 수 없습니다. 이 그룹으로 준 파일·사이트·앱 권한도 함께 사라집니다.');
  if ((g.groupTypes || []).indexOf('DynamicMembership') >= 0 || g.membershipRule) warns.push('동적 그룹(규칙으로 회원이 정해짐)입니다.');
  return { warns, strong, restorable: kind === 'm365' };
}

/** 지우기 확인 창에 보일 회원 수·소유자·사이트 */
export async function loadDelGroupInfo(call: CenterCall, g: ICGroup): Promise<IDelGroupInfo> {
  const out: IDelGroupInfo = {};
  await Promise.all([
    allPages<{ id: string }>(call, `/groups/${enc(g.id)}/members?$select=id&$top=999`)
      .then((x) => (out.members = x.length))
      .catch(() => undefined),
    allPages<{ displayName?: string }>(call, `/groups/${enc(g.id)}/owners?$select=displayName&$top=999`)
      .then((x) => (out.owners = x.map((o) => String(o.displayName || '')).filter((n) => !!n)))
      .catch(() => undefined),
    delGroupKind(g) === 'm365'
      ? call<{ webUrl?: string }>('GET', `/groups/${enc(g.id)}/sites/root?$select=webUrl`)
          .then((x) => (out.siteUrl = x.webUrl || undefined))
          .catch(() => undefined)
      : Promise.resolve(undefined)
  ]);
  return out;
}

/** 실행기로 지울 메일 그룹 건(op drop, 회원 칸은 지운 사람) */
export function dropGroupOp(g: ICGroup, me: { name: string; mail: string }): IMailOp {
  return { g: lower(g.mail), m: lower(me.mail), op: 'drop', x: g.id, name: me.name, gName: g.displayName };
}

/**
 * Microsoft 365 그룹·보안 그룹 지우기(Graph). 기록을 먼저 남기고 지운다.
 * Microsoft 365 그룹은 기록의 '되돌리기'나 지운 그룹 목록에서 30일 안에 되살린다. 메일 그룹은 실행기(dropGroupOp)로.
 */
export async function deleteCenterGroup(
  d: ICDeps,
  g: ICGroup,
  info: IDelGroupInfo = {},
  opts: { isClass?: (g: ICGroup) => boolean; appUse?: (g: ICGroup) => string | undefined } = {}
): Promise<ICApplyResult> {
  const kind = delGroupKind(g);
  if (kind === 'mail') throw new Error('메일 그룹은 Azure 실행기로 지웁니다.');
  const chk = deleteGroupCheck(g, info, opts.isClass, opts.appUse);
  if (chk.block) throw new Error(chk.block);
  await guardHistory(d);
  const list0 = runsOf(await d.loadHistory());
  const other = othersRunning(list0, d.me.mail, nowMs(d));
  if (other) throw new Error(busyText(other));
  const step: ICRunStep = {
    kind: 'deleteGroup',
    ref: kind,
    label: `그룹 지우기 · ${DEL_KIND_TEXT[kind]}`,
    before: `회원 ${info.members !== undefined ? `${info.members}명` : '?'}${(g.assignedLicenses || []).length ? ' · 그룹 라이선스' : ''}${isTeamGroup(g) ? ' · Teams 팀' : ''}`,
    after: kind === 'm365' ? '지움(30일 안에 되살릴 수 있음)' : '지움(되살릴 수 없음)'
  };
  // 되살릴 수 없는 보안 그룹은 처음부터 되돌리기 단추가 뜨지 않게(끊긴 기록 포함)
  if (kind !== 'm365') {
    step.undo = 'none';
    step.undoNote = '보안 그룹은 지우면 되살릴 수 없습니다.';
  }
  const row: ICRunRow = { userId: g.id, name: g.displayName, upn: g.mail || '', steps: [step] };
  const run: ICRun = { at: nowIso(d), by: d.me.name, byMail: d.me.mail, kind: 'deleteGroup', summary: `그룹 지우기 · ${g.displayName}`, test: d.test || undefined, status: 'running', rows: [row] };
  await startRun(d, run, '기록을 남기지 못해 아무것도 지우지 않았습니다.');
  if (d.test) step.result = 'simulated';
  else {
    try {
      await d.call('DELETE', `/groups/${enc(g.id)}`, undefined, undefined, W);
      step.result = 'ok';
    } catch (e) {
      // 404: 응답만 끊겨 다시 보낸 요청이 '없음'을 받았을 수 있다(먼저 보낸 요청이 지움). 지운 그룹 목록에 있으면 지운 것
      const gone = st(e) === 404 && (kind !== 'm365' || (await d.call('GET', `/directory/deletedItems/${enc(g.id)}?$select=id`).then(() => true, () => false)));
      if (gone) step.result = 'ok';
      else {
        step.result = 'fail';
        step.error = st(e) === 404 ? '그룹을 찾지 못했습니다(이미 지워졌을 수 있음).' : centerError(e, 'deleteGroup');
      }
    }
  }
  run.status = step.result === 'fail' ? 'failed' : 'done';
  const saved = await saveTwice(d, run);
  return { run, ok: step.result === 'ok' ? 1 : 0, failed: step.result === 'fail' ? 1 : 0, simulated: step.result === 'simulated' ? 1 : 0, passwords: [], saveFailed: !saved || undefined };
}

export interface IDeletedGroup {
  id: string;
  displayName: string;
  mail?: string | null;
  deletedDateTime?: string | null;
}
/** 지운 Microsoft 365 그룹(30일 안, 되살릴 수 있는 것) */
export async function loadDeletedGroups(call: CenterCall): Promise<IDeletedGroup[]> {
  const list = await allPages<IDeletedGroup>(call, '/directory/deletedItems/microsoft.graph.group?$select=id,displayName,mail,deletedDateTime&$top=100', 10);
  return list.sort((a, b) => String(b.deletedDateTime || '').localeCompare(String(a.deletedDateTime || '')));
}
export async function restoreDeletedGroup(call: CenterCall, id: string): Promise<void> {
  await call('POST', `/directory/deletedItems/${enc(id)}/restore`, undefined, undefined, W);
}

// ---------------------------------------------------------------- 읽기

/** 쪽 수 한도에 걸려 끝까지 읽지 못한 목록 표시(E-40). 배열에 보이지 않는 표시로 붙는다 */
const PARTIAL = '__rsPartial';
/** 쪽 수 한도에 걸려 일부만 읽은 목록인가 */
export function isPartialList(list: unknown): boolean {
  return !!list && !!(list as { [k: string]: unknown })[PARTIAL];
}

async function allPages<T>(call: CenterCall, first: string, max: number = 50): Promise<T[]> {
  const out: T[] = [];
  let next: string | undefined = first;
  for (let i = 0; next && i < max; i++) {
    const page: { value?: T[]; '@odata.nextLink'?: string } = await call('GET', next);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  // 한도에서 멈췄으면 조용히 넘어가지 않고 '일부만 읽음'으로 표시한다
  if (next) Object.defineProperty(out, PARTIAL, { value: true, enumerable: false });
  return out;
}

export const loadCenterUsers = (call: CenterCall): Promise<ICUser[]> => allPages<ICUser>(call, `/users?$select=${CUSER_SELECT}&$top=999`);
export const loadCenterGroups = (call: CenterCall): Promise<ICGroup[]> => allPages<ICGroup>(call, `/groups?$select=${CGROUP_SELECT}&$top=999`);

/** 그룹의 사용자 회원(바로 아래 회원만. 그룹 안 그룹은 넣지 않음) */
export async function loadGroupUserIds(call: CenterCall, groupId: string): Promise<string[]> {
  const list = await allPages<{ id: string }>(call, `/groups/${enc(groupId)}/members/microsoft.graph.user?$select=id&$top=999`);
  return list.map((x) => x.id);
}
export async function loadGroupOwnerIds(call: CenterCall, groupId: string): Promise<string[]> {
  try {
    const list = await allPages<{ id: string }>(call, `/groups/${enc(groupId)}/owners/microsoft.graph.user?$select=id&$top=999`);
    return list.map((x) => x.id);
  } catch {
    return [];
  }
}

export async function loadCenterSkus(call: CenterCall, scopes?: string[]): Promise<ISaSku[]> {
  const r = await call<{ value: (ISaSku & { prepaidUnits?: { enabled: number }; consumedUnits?: number; capabilityStatus?: string; appliesTo?: string })[] }>(
    'GET',
    '/subscribedSkus?$select=skuId,skuPartNumber,prepaidUnits,consumedUnits,capabilityStatus,appliesTo',
    undefined,
    undefined,
    scopes
  );
  return sortSkus(
    (r.value || [])
      .filter((s) => s.appliesTo !== 'Company')
      .map((s) => ({
        skuId: s.skuId,
        skuPartNumber: s.skuPartNumber,
        enabled: s.capabilityStatus && s.capabilityStatus !== 'Enabled' && s.capabilityStatus !== 'Warning' ? 0 : (s.prepaidUnits && s.prepaidUnits.enabled) || 0,
        consumed: s.consumedUnits || 0
      }))
  );
}

/** 대상들의 관리자(상사). 4명씩 나눠 읽는다 */
export async function loadManagers(call: CenterCall, ids: string[]): Promise<{ [userId: string]: IPersonRef | null }> {
  const out: { [userId: string]: IPersonRef | null } = {};
  await pool(ids, 4, async (id) => {
    try {
      const m = await call<{ id: string; displayName?: string }>('GET', `/users/${enc(id)}/manager?$select=id,displayName`);
      out[id] = m && m.id ? { id: m.id, name: m.displayName || '' } : null;
    } catch (e) {
      if (st(e) === 404) out[id] = null;
      else throw e;
    }
  });
  return out;
}

const ROLE_KO: { [k: string]: string } = {
  'Global Administrator': '전역 관리자',
  'User Administrator': '사용자 관리자',
  'Privileged Role Administrator': '권한 있는 역할 관리자',
  'Exchange Administrator': 'Exchange 관리자',
  'SharePoint Administrator': 'SharePoint 관리자',
  'Teams Administrator': 'Teams 관리자',
  'Groups Administrator': '그룹 관리자',
  'License Administrator': '라이선스 관리자',
  'Password Administrator': '비밀번호 관리자',
  'Helpdesk Administrator': '기술 지원 관리자',
  'Authentication Administrator': '인증 관리자',
  'Privileged Authentication Administrator': '권한 있는 인증 관리자',
  'Security Administrator': '보안 관리자',
  'Billing Administrator': '청구 관리자',
  'Global Reader': '전역 읽기 권한자',
  'Directory Readers': '디렉터리 읽기 권한자'
};
const roleName = (n: string): string => ROLE_KO[n] || n;
/**
 * 관리자 역할이 있는 계정. 권한(RoleManagement.Read.Directory)이 필요해 실행 때 읽는다.
 * 역할마다 회원을 쪽 넘김으로 읽고($expand는 20명까지만 줌), 역할을 받은 그룹은 그 회원까지 펼친다.
 * 대기 중(PIM) 역할도 읽을 수 있으면 넣는다(라이선스가 없으면 조용히 건너뜀).
 */
function isBadRequest(e: unknown): boolean {
  return !!e && typeof e === 'object' && (e as { status?: number }).status === 400;
}
export async function loadRoleHolders(call: CenterCall, scopes?: string[]): Promise<{ [userId: string]: string[] }> {
  const c: CenterCall = (m, p, b, h) => call(m, p, b, h, scopes);
  const out: { [userId: string]: string[] } = {};
  const add = (id: string, name: string): void => {
    const l = (out[id] = out[id] || []);
    if (l.indexOf(name) < 0) l.push(name);
  };
  /** 학교(테넌트)에 따라 $top·$select·형 변환을 받지 않아 400이 날 수 있어, 그때는 더 단순한 주소로 다시 읽는다 */
  const pages = async <T,>(paths: string[]): Promise<T[]> => {
    let last: unknown;
    for (const p of paths) {
      try {
        return await allPages<T>(c, p);
      } catch (e) {
        last = e;
        if (!isBadRequest(e)) throw e;
      }
    }
    throw last;
  };
  const groupsSeen: { [id: string]: boolean } = {};
  const expandGroup = async (gid: string, name: string): Promise<void> => {
    if (groupsSeen[`${gid}/${name}`]) return;
    groupsSeen[`${gid}/${name}`] = true;
    const g = enc(gid);
    const mem = await pages<{ id: string; '@odata.type'?: string }>([
      `/groups/${g}/transitiveMembers/microsoft.graph.user?$select=id&$top=999`,
      `/groups/${g}/transitiveMembers?$select=id`,
      `/groups/${g}/transitiveMembers`
    ]);
    mem.forEach((m) => {
      const t = String(m['@odata.type'] || '');
      if (!t || /user$/i.test(t)) add(m.id, name);
    });
  };
  type Obj = { id: string; '@odata.type'?: string };
  const roles = await pages<{ id: string; displayName: string; roleTemplateId?: string }>(['/directoryRoles?$select=id,displayName,roleTemplateId', '/directoryRoles']);
  const byTemplate: { [t: string]: string } = {};
  roles.forEach((r) => {
    if (r.roleTemplateId) byTemplate[r.roleTemplateId] = roleName(r.displayName);
  });
  await pool(roles, 4, async (role) => {
    const name = roleName(role.displayName);
    // 역할 회원 목록은 $top을 받지 않는다(400). $select만 쓰고, 그것도 안 되면 그냥 읽는다
    const mem = await pages<Obj>([`/directoryRoles/${enc(role.id)}/members?$select=id`, `/directoryRoles/${enc(role.id)}/members`]);
    for (const m of mem) {
      const t = String(m['@odata.type'] || '');
      if (/group$/i.test(t)) await expandGroup(m.id, name);
      else if (!t || /user$/i.test(t)) add(m.id, name);
    }
  });
  try {
    const el = await allPages<{ principalId: string; roleDefinitionId: string; principal?: Obj }>(
      c,
      '/roleManagement/directory/roleEligibilitySchedules?$select=principalId,roleDefinitionId&$expand=principal'
    );
    for (const e of el) {
      const name = `${byTemplate[e.roleDefinitionId] || '관리자 역할'}(대기)`;
      const t = String((e.principal && e.principal['@odata.type']) || '');
      if (/group$/i.test(t)) await expandGroup(e.principalId, name);
      else if (!/servicePrincipal$/i.test(t)) add(e.principalId, name);
    }
  } catch {
    /* PIM(Entra ID P2)이 없거나 읽을 수 없음 */
  }
  return out;
}
/** 막을 필요가 없는 역할(읽기 전용 등) */
const HARMLESS = ['디렉터리 읽기 권한자', 'Guest Inviter'];
export function adminRolesOnly(map: { [userId: string]: string[] }): { [userId: string]: string[] } {
  const out: { [userId: string]: string[] } = {};
  Object.keys(map).forEach((id) => {
    const r = map[id].filter((x) => HARMLESS.indexOf(x.replace(/\(대기\)$/, '')) < 0);
    if (r.length) out[id] = r;
  });
  return out;
}

// ---------------------------------------------------------------- 고르기 도우미

/** 이름·메일·부서로 찾기(띄어쓰기 무시) */
export function searchCenterUsers(users: ICUser[], q: string, max: number = 30): ICUser[] {
  const k = String(q || '').replace(/\s/g, '').toLowerCase();
  if (!k) return [];
  const hit = (s?: string | null): boolean => String(s || '').replace(/\s/g, '').toLowerCase().indexOf(k) >= 0;
  return users
    .filter((u) => hit(u.displayName) || hit(u.userPrincipalName) || hit(u.mail) || hit(u.department))
    .sort((a, b) => {
      const sa = String(a.displayName || '').replace(/\s/g, '').toLowerCase().indexOf(k) === 0 ? 0 : 1;
      const sb = String(b.displayName || '').replace(/\s/g, '').toLowerCase().indexOf(k) === 0 ? 0 : 1;
      return sa - sb || String(a.displayName || '').localeCompare(String(b.displayName || ''), 'ko');
    })
    .slice(0, max);
}

/**
 * 붙여 넣은 목록으로 찾기: 줄·쉼표·띄어쓰기로 나눈 낱말마다
 * - 메일 주소(계정 주소·메일·별칭)와 같으면 그 계정
 * - @ 없는 글자는 계정 이름(@ 앞)과 같거나 '_뒤'가 같으면(예: 30101 → 26_30101@…) 그 계정, 여럿이면 '헷갈림'
 * - 끝이 *이면 앞부분이 같은 계정 모두(예: 24_* → 2024학년도 입학생)
 */
export function matchPasted(users: ICUser[], text: string): { found: ICUser[]; missing: string[]; ambiguous: string[] } {
  const words = String(text || '')
    .split(/[\s,;]+/)
    .map((w) => w.trim().replace(/^['"<(]+|['">)]+$/g, ''))
    .filter((w) => !!w);
  const found: ICUser[] = [];
  const seen: { [id: string]: boolean } = {};
  const missing: string[] = [];
  const ambiguous: string[] = [];
  const push = (u: ICUser): void => {
    if (seen[u.id]) return;
    seen[u.id] = true;
    found.push(u);
  };
  const local = (u: ICUser): string => lower(u.userPrincipalName).split('@')[0];
  words.forEach((w0) => {
    const w = lower(w0);
    let hit: ICUser[];
    if (/\*$/.test(w)) {
      const pre = w.slice(0, -1);
      hit = pre.length >= 2 ? users.filter((u) => local(u).indexOf(pre) === 0 && !isGuest(u)) : [];
      if (!hit.length) missing.push(w0);
      hit.forEach(push);
      return;
    }
    if (w.indexOf('@') > 0) {
      hit = users.filter(
        (u) => lower(u.userPrincipalName) === w || lower(u.mail) === w || (u.proxyAddresses || []).some((p) => lower(p).replace(/^smtp:/, '') === w)
      );
    } else {
      hit = users.filter((u) => local(u) === w);
      if (!hit.length) hit = users.filter((u) => local(u).split('_').slice(-1)[0] === w && local(u).indexOf('_') > 0);
    }
    if (hit.length === 1) push(hit[0]);
    else if (hit.length > 1) ambiguous.push(w0);
    else missing.push(w0);
  });
  return { found, missing, ambiguous };
}

/** 대상 목록에 더하기(겹치면 한 번). 몇 명이 새로 들어갔는지도 */
export function addTargets(cur: ICUser[], more: ICUser[]): { list: ICUser[]; added: number; over: number } {
  const have: { [id: string]: boolean } = {};
  cur.forEach((u) => (have[u.id] = true));
  const list = cur.slice();
  let added = 0;
  let over = 0;
  more.forEach((u) => {
    if (have[u.id]) return;
    if (list.length >= CENTER_MAX_TARGETS) {
      over++;
      return;
    }
    have[u.id] = true;
    list.push(u);
    added++;
  });
  return { list, added, over };
}

/** 라이선스 이름 목록(계정 표에 보일 것) */
export function licenseNames(u: ICUser, skus: ISaSku[]): string {
  return (u.assignedLicenses || [])
    .map((l) => skuOf(skus, l.skuId))
    .filter((s) => !!s)
    .map((s) => skuName(s!))
    .join(', ');
}

/** 결과 엑셀(비밀번호 포함은 받는 사람이 따로 보관) */
export const PASSWORD_HEADERS = ['이름', 'MS 계정(로그인 주소)', '임시 비밀번호', '첫 로그인 때 바꾸기'];
export function passwordRows(list: { name: string; upn: string; password: string }[], force: boolean): string[][] {
  return [PASSWORD_HEADERS.slice()].concat(list.map((p) => [p.name, p.upn, p.password, force ? '예' : '아니요']));
}
