import { silentScopes } from './graph';
import { IMailOp, isRunnerGroup } from './exoRunner';
import { checkPassword } from './classPassword';
import { ISaGroup, ISaSku, groupProblem, groupViaExchange, isStudentUpn, isTeamGroup, skuName } from './studentAccounts';
import { isNoStudentNote, studentGroupBlock } from './noStudentGroups';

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
  /** 학생을 넣을 수 없는 팀(그룹) id(noStudentTeamIds(settings), 12회차 g1). 주지 않아도 학교 전체 팀은 늘 막는다 */
  noStudentTeams?: readonly string[];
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
export function licenseGroupsFor(groups: ICGroup[], skuId: string, noStudent?: readonly string[]): ICGroup[] {
  if (!skuId) return [];
  // 메일 그룹도 고른다(만든 뒤 메일 그룹 실행기·명령으로 넣음). 동적 그룹·관리자 역할 그룹은 앱에서 넣지 않는다.
  // 학생 계정을 만들 때(noStudent를 줌)는 학생을 넣을 수 없는 팀(그룹)을 미리 고르지 않는다(12회차 g1)
  return groups.filter(
    (g) => (g.assignedLicenses || []).some((l) => l.skuId === skuId) && !g.membershipRule && (isMailOnlyGroup(g) || !groupBlockReason(g)) && !(noStudent && studentGroupBlock(g, noStudent))
  );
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
      // 학생 계정은 학생을 넣을 수 없는 팀(학교 전체 팀 등)에 넣지 않는다(교직원 계정은 넣어도 됨, 12회차 g1)
      const why = (isStudent(u) ? studentGroupBlock({ id: gid, displayName: g && g.displayName }, ctx.noStudentTeams) : undefined) || groupBlockReason(g);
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

/** 앱이 바꾸지 않아 메일 그룹 명령·실행기로 돌릴 단계. 학생을 넣을 수 없는 팀이라 막은 단계는 돌리지 않는다(12회차 g1) */
const mailStep = (s: ICStep): boolean => s.state === 'blocked' && !isNoStudentNote(s.note);

/** 메일 그룹 회원 바꾸기 명령(미리 보기에 붙여 보여 줌) */
export function planScripts(p: ICPlan, t: ICTasks, groups: { [id: string]: ICGroup }, off?: { [userId: string]: boolean }): string[] {
  const out: string[] = [];
  const upns = (gid: string, kind: CStepKind): string[] =>
    p.rows.filter((r) => !(off && off[r.user.id]) && r.steps.some((s) => s.kind === kind && s.ref === gid && mailStep(s))).map((r) => r.user.userPrincipalName);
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
  const rows = (gid: string, kind: CStepKind): ICRow[] => p.rows.filter((r) => !(off && off[r.user.id]) && r.steps.some((s) => s.kind === kind && s.ref === gid && mailStep(s)));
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
/**
 * 권한 명단 확인 전 기록 판정을 미룰 때 안내(R3F-9). 누가 무엇을 하는지(R4U-16): 보호 전·믿지 못함이면 기본 관리자가
 * '명단 옮기기 확인', 잠깐 읽지 못한 것이면 잠시 뒤 다시 열기(관리센터 담당자는 관리 화면을 열 수 없으므로 기본 관리자에게 부탁)
 */
export const HISTORY_HOLD_NOTE =
  "관리자·담당자 명단(권한 명단)을 아직 확인하지 못해, 관리센터 기록 파일을 마지막으로 고친 분이 관리자·담당자인지 판정을 미룹니다. 명단 보호를 아직 시작하지 않았다면 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 누르면 다시 판정합니다(관리센터 담당자는 기본 관리자에게 부탁해 주세요). 명단을 잠깐 읽지 못한 것이면 잠시 뒤 이 화면을 다시 열어 주세요. 그동안 새 작업은 할 수 있고, 기록대로 되돌리기만 멈춥니다. '기록 새로 시작'은 누르지 않아도 됩니다.";
/** 권한 명단 확인 전 되돌리기를 멈출 때 까닭(R4U-16: 누가 무엇을) */
export const HISTORY_HOLD_ROLLBACK =
  "관리자·담당자 명단(권한 명단)을 확인하기 전이라 기록대로 되돌리지 않습니다. 기본 관리자가 ⚙️ 관리 › 담당자·권한에서 '명단 옮기기 확인'을 누른 뒤(명단을 잠깐 읽지 못한 것이면 잠시 뒤 이 화면을 다시 열어) 다시 해 주세요.";

/**
 * 기록 파일 판정(historyTamper 결과)을 권한 명단 상태에 맞게(R3F-9).
 * 명단을 아직 믿을 수 없으면(첫날 등) 지금 명단은 기본 관리자뿐이라, 다른 관리자가 쓴 기록도 '관리자 아님'으로 보인다:
 * 경고(tamper) 대신 보류 안내(hold)를 보이고, 기록의 id를 그대로 쓰는 되돌리기만 막는다(block).
 */
export function historyHold(why: string | undefined, notReady: boolean, op?: 'rollback'): { tamper?: string; hold?: string; block?: string } {
  if (!why) return {};
  if (!notReady) return { tamper: why, block: why };
  return { hold: HISTORY_HOLD_NOTE, block: op === 'rollback' ? HISTORY_HOLD_ROLLBACK : undefined };
}

/** 목록을 일부만 읽었을 때 안내 첫 문장(R3U-24) */
export function partialListText(users: boolean, groups: boolean): string {
  const what = users && groups ? '계정과 그룹' : users ? '계정' : '그룹';
  return `학교 ${what}이 너무 많아 목록을 일부만 읽었습니다.`;
}

/** m365Center.ts가 함께 쓰는 내부 도구(파일을 나누며 옮김. 다른 곳에서는 쓰지 않는다) */
export const centerInternals = { W, lower, skuLeft, skuOf, skuTitle };
