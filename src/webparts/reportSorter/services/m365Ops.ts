/**
 * 선생님 계정 그룹·라이선스 바꾸기(1.86.0). accountSync(부서·직책·내선·사무실)에 붙여 쓴다.
 *  - 엑셀 '그룹'·'라이선스' 칸 = 그 선생님이 가질 전체 목록. 빈 칸은 그대로, '-'는 앱이 바꿀 수 있는 것을 모두 뺌
 *  - 지금 목록과 비교해 넣을 것·뺄 것을 만든다. 앱이 바꿀 수 없는 그룹(동적·학교 서버 동기화·메일 그룹·역할 그룹·수업 팀)과
 *    그룹으로 받은 라이선스는 목록에 없어도 빼지 않는다
 *  - 실행·되돌리기는 accountSync의 applyAcctPlan·rollbackAcctRun 안에서 한 사람씩 함께 한다
 */
import { ISaGroup, ISaSku, groupProblem, isTeamGroup, skuName } from './studentAccounts';
import { isRunnerGroup } from './exoRunner';
import { isNoStudentGroup, latestNoStudentTeamIds, noStudentGroupText, studentGroupBlock } from './noStudentGroups';

const S = (x: string): string => `https://graph.microsoft.com/${x}`;
/** 그룹·라이선스까지 바꿀 때 받는 권한(학생 계정 학년 전환과 같은 권한이라 한 번 동의하면 함께 쓴다) */
export const ACCESS_SCOPES = [S('User.ReadWrite.All'), S('GroupMember.ReadWrite.All'), S('LicenseAssignment.ReadWrite.All')];
/** 라이선스(구독) 이름 읽기 */
export const SKU_READ_SCOPES = [S('LicenseAssignment.ReadWrite.All')];

export type AccessKind = 'groups' | 'licenses';
export const ACCESS_LABEL: Record<AccessKind, string> = { groups: '그룹', licenses: '라이선스' };
/** 라이선스를 처음 줄 때 비어 있으면 넣는 사용 위치(국가) */
export const DEFAULT_USAGE_LOCATION = 'KR';

export interface IAcctGroup extends ISaGroup {
  isAssignableToRole?: boolean | null;
  creationOptions?: string[];
  /** 그룹 기반 라이선스 */
  assignedLicenses?: { skuId: string }[];
}

export interface ILicState {
  skuId: string;
  assignedByGroup?: string | null;
  disabledPlans?: string[];
  state?: string;
}

/** 계정 하나의 라이선스 상태(assignedLicenses + licenseAssignmentStates) */
export interface ILicUser {
  assignedLicenses?: { skuId: string; disabledPlans?: string[] }[] | null;
  licenseAssignmentStates?: ILicState[] | null;
  usageLocation?: string | null;
}

export interface IAccessData {
  groups: IAcctGroup[];
  /** 계정 id → 직접 속한 그룹 id */
  memberOf: { [userId: string]: string[] };
  skus: ISaSku[];
  /** 라이선스 이름을 읽지 못함(권한 동의 전). 라이선스 칸이 있으면 오류 */
  skuError?: string;
  /** 그룹을 읽지 못함 */
  groupError?: string;
}

export interface IGroupRef {
  id: string;
  name: string;
  /** 메일 그룹(자동 실행기로 바꿈)의 메일 주소 */
  mail?: string;
  team?: boolean;
  /** 라이선스를 주는 그룹(빼면 라이선스도 없어질 수 있음) */
  lic?: boolean;
  /** 실행 결과 */
  r?: 'ok' | 'fail' | 'simulated';
  err?: string;
  /** 되돌리기 결과 */
  u?: 'ok' | 'fail' | 'simulated' | 'none';
}

export interface ILicRef {
  skuId: string;
  name: string;
  /** 뺄 때 꺼 두었던 기능(되돌릴 때 그대로) */
  disabledPlans?: string[];
  r?: 'ok' | 'fail' | 'simulated';
  err?: string;
  u?: 'ok' | 'fail' | 'simulated' | 'none';
}

export interface IAccessChange {
  groupsAdd: IGroupRef[];
  groupsRemove: IGroupRef[];
  licAdd: ILicRef[];
  licRemove: ILicRef[];
  /** 라이선스를 주려고 비어 있던 사용 위치를 정함 */
  usageLocation?: string;
  /** 메일 그룹(배포 목록·메일 사용 보안 그룹): 앱이 바로 바꾸지 않고 메일 그룹 자동 실행기로(실행 뒤 따로) */
  mailAdd?: IGroupRef[];
  mailRemove?: IGroupRef[];
}

export const accessEmpty = (a?: IAccessChange): boolean =>
  !a || (!a.groupsAdd.length && !a.groupsRemove.length && !a.licAdd.length && !a.licRemove.length && !(a.mailAdd || []).length && !(a.mailRemove || []).length);

/** 메일 그룹 자동 실행기로 바꿔도 되는 그룹인지(관리 › 실행기 자동 작업에서 허용한 그룹). 화면이 실행기 설정으로 만든다 */
export type MailOk = (g: IAcctGroup) => boolean;

// ---------------------------------------------------------------- 칸 읽기

/** 칸 → 이름 목록. 쉼표·세미콜론·줄바꿈으로 나눈다 */
export function splitList(v: string): string[] {
  const out: string[] = [];
  String(v || '')
    .split(/[,;\n\r，；、]+/)
    .map((x) => x.replace(/\s+/g, ' ').trim())
    .filter((x) => !!x)
    .forEach((x) => {
      if (out.indexOf(x) < 0) out.push(x);
    });
  return out;
}

const key = (s: string): string =>
  String(s || '')
    .replace(/[！-～]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/\s+/g, '')
    .toLowerCase();

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Teams 수업 팀(교육용 Teams에서 만든 팀): 앱에서 넣고 빼지 않는다 */
export const isClassTeam = (g: IAcctGroup): boolean => (g.creationOptions || []).some((o) => /classassignments/i.test(o));
/** 이 메일 그룹은 앱이 아니라 자동 실행기로 바꾼다 */
export const mailRoute = (g: IAcctGroup, mailOk?: MailOk): boolean => !!mailOk && !!g.mail && !g.isAssignableToRole && !isClassTeam(g) && isRunnerGroup(g) && mailOk(g);

/** 앱이 회원을 바꾸지 않는 그룹이면 그 이유 */
export function groupBlock(g: IAcctGroup, mailOk?: MailOk): string | undefined {
  if (mailRoute(g, mailOk)) return undefined;
  if (g.isAssignableToRole) return `'${g.displayName}'은 관리자 역할을 줄 수 있는 그룹이라 앱에서 회원을 바꾸지 않습니다(Microsoft 365 관리 센터에서 바꿔 주세요).`;
  if (isClassTeam(g)) return `'${g.displayName}'은 Teams 수업 팀이라 앱에서 넣고 빼지 않습니다. Teams에서 바꿔 주세요.`;
  const types = g.groupTypes || [];
  if (g.mailEnabled && g.securityEnabled && types.indexOf('Unified') < 0 && types.indexOf('DynamicMembership') < 0 && !g.membershipRule && !g.onPremisesSyncEnabled)
    return `'${g.displayName}'은 메일 사용 보안 그룹이라 Microsoft 365가 앱에서 회원을 바꾸지 못하게 합니다. Exchange 관리 센터 › 받는 사람 › 그룹에서 바꾸거나, 관리 › 실행기 자동 작업에서 이 그룹을 허용해 주세요.`;
  // 배포 목록(메일 그룹)도 Graph로 회원을 바꿀 수 없다(학생 쪽 groupProblem은 명령 파일로 처리하므로 여기서 막는다)
  if (g.mailEnabled && !g.securityEnabled && types.indexOf('Unified') < 0 && types.indexOf('DynamicMembership') < 0 && !g.membershipRule && !g.onPremisesSyncEnabled)
    return `'${g.displayName}'은 메일 그룹(배포 목록)이라 Microsoft 365가 앱에서 회원을 바꾸지 못하게 합니다. Exchange 관리 센터 › 받는 사람 › 그룹에서 바꾸거나, 관리 › 실행기 자동 작업에서 이 그룹을 허용해 주세요.`;
  return groupProblem(g);
}
export const groupManaged = (g: IAcctGroup, mailOk?: MailOk): boolean => !groupBlock(g, mailOk);

/** 그룹 이름(또는 메일·id) → 그룹 찾기용 */
export interface IGroupIndex {
  byId: { [id: string]: IAcctGroup };
  byKey: { [k: string]: IAcctGroup[] };
}

export function indexGroups(groups: IAcctGroup[]): IGroupIndex {
  const byId: { [id: string]: IAcctGroup } = {};
  const byKey: { [k: string]: IAcctGroup[] } = {};
  const add = (k: string, g: IAcctGroup): void => {
    if (!k) return;
    const l = (byKey[k] = byKey[k] || []);
    if (l.indexOf(g) < 0) l.push(g);
  };
  groups.forEach((g) => {
    byId[g.id.toLowerCase()] = g;
    add(key(g.displayName), g);
    if (g.mail) add(key(g.mail), g);
  });
  return { byId, byKey };
}

/** 엑셀·양식에 적는 그룹 이름: 이름이 겹치면 메일, 메일도 없으면 id */
export function groupLabel(g: IAcctGroup, idx: IGroupIndex): string {
  const same = idx.byKey[key(g.displayName)] || [];
  // 이름에 나눔 글자(쉼표 등)가 있거나 이름이 겹치면 메일, 메일도 없으면 id
  if (same.length <= 1 && !/[,;\n\r，；、]/.test(g.displayName) && !GUID.test(g.displayName.trim())) return g.displayName;
  return g.mail ? g.mail.toLowerCase() : g.id;
}

export function findGroup(token: string, idx: IGroupIndex): { group?: IAcctGroup; error?: string } {
  const t = token.trim();
  const id = /\[([0-9a-f-]{36})\]\s*$/i.exec(t);
  const g0 = GUID.test(t) ? idx.byId[t.toLowerCase()] : id ? idx.byId[id[1].toLowerCase()] : undefined;
  if (g0) return { group: g0 };
  const l = idx.byKey[key(t)] || [];
  if (l.length === 1) return { group: l[0] };
  if (l.length > 1) return { error: `그룹 '${t}'과(와) 이름이 같은 그룹이 ${l.length}개입니다. 그룹 메일 주소로 적어 주세요(${l.map((g) => g.mail || g.id).join(', ')}).` };
  return { error: `그룹 '${t}'을(를) 찾지 못했습니다. 이름을 확인해 주세요('지금 값을 채운 양식'에 적힌 이름 그대로).` };
}

/** 라이선스 이름 → 구독. 앱의 한글 이름, 제품 코드(skuPartNumber), id 모두 받는다 */
export function findSku(token: string, skus: ISaSku[]): { sku?: ISaSku; error?: string } {
  const t = key(token).replace(/[()（）]/g, '');
  const hit = skus.filter((s) => [skuName(s), s.skuPartNumber, s.skuId].some((n) => key(n).replace(/[()（）]/g, '') === t));
  if (hit.length === 1) return { sku: hit[0] };
  if (hit.length > 1) return { error: `라이선스 '${token}'이(가) 여러 개입니다. 제품 코드(${hit.map((s) => s.skuPartNumber).join(', ')})로 적어 주세요.` };
  return {
    error: `라이선스 '${token}'을(를) 찾지 못했습니다. 학교에 있는 라이선스: ${skus.map((s) => skuName(s)).join(', ') || '(없음)'}.`
  };
}

/** 양식에 적는 라이선스 이름(한글 이름이 겹치면 제품 코드) */
export function licLabel(s: ISaSku, skus: ISaSku[]): string {
  const n = skuName(s);
  return skus.filter((x) => skuName(x) === n).length > 1 ? s.skuPartNumber : n;
}

/** 직접 받은 라이선스(그룹으로 받은 것 빼고) → 꺼 둔 기능 */
export function directLicenses(u: ILicUser): { [skuId: string]: string[] } {
  const out: { [skuId: string]: string[] } = {};
  const states = Array.isArray(u.licenseAssignmentStates) ? u.licenseAssignmentStates : undefined;
  if (states && states.length) {
    states.filter((s) => !s.assignedByGroup).forEach((s) => (out[s.skuId.toLowerCase()] = (s.disabledPlans || []).slice()));
    return out;
  }
  (u.assignedLicenses || []).forEach((l) => (out[l.skuId.toLowerCase()] = (l.disabledPlans || []).slice()));
  return out;
}

/** 그룹으로 받은 라이선스 id */
export function groupLicenses(u: ILicUser): string[] {
  const states = Array.isArray(u.licenseAssignmentStates) ? u.licenseAssignmentStates : [];
  const out: string[] = [];
  states.filter((s) => !!s.assignedByGroup).forEach((s) => {
    const k = s.skuId.toLowerCase();
    if (out.indexOf(k) < 0) out.push(k);
  });
  return out;
}

export interface IAccessPlanResult {
  access?: IAccessChange;
  errors: string[];
  warnings: string[];
  /** 읽지 못해 이번에는 바꾸지 않은 칸(줄 오류로 만들지 않고 화면에 한 번만 알림) */
  skipped: AccessKind[];
  /** 이 사람 계획에서 라이선스가 빠져 남는 수(구독 id → 개수) */
  freed: { [skuId: string]: number };
  /** 이 사람 계획에서 새로 쓰는 수 */
  used: { [skuId: string]: number };
}

/** 남은 라이선스 수(계획 전체에서 함께 줄여 간다) */
export type SkuLeft = { [skuId: string]: number };

export function skuLeft(skus: ISaSku[]): SkuLeft {
  const out: SkuLeft = {};
  skus.forEach((s) => (out[s.skuId.toLowerCase()] = Math.max(0, s.enabled - s.consumed)));
  return out;
}

export interface IPlanAccessOpts {
  /** 남은 라이선스 수. 주면 모자랄 때 오류(계획에 쓰면 그만큼 줄인다). 없으면 세지 않음 */
  left?: SkuLeft;
  /** 양식을 받을 때의 목록(있으면 그때 있던 것 중 지운 것만 뺀다. 그 뒤 새로 생긴 것은 그대로) */
  base?: { groups?: string[]; licenses?: string[] };
  /** 내 계정(라이선스 빼기를 막는다) */
  isMe?: boolean;
  /** 메일 그룹 자동 실행기로 바꿔도 되는 그룹 */
  mailOk?: MailOk;
  /** 학생 계정(학생을 넣을 수 없는 팀에는 넣지 않는다. 선생님 계정 화면이라 보통은 앞에서 이미 걸러진다) */
  student?: boolean;
  /** 관리 › 파일·연결 '학생을 넣을 수 없는 팀' id(학교 전체 팀은 늘 포함) */
  noStudentTeams?: readonly string[];
}

/** 처음 목록 이름 → id. 못 찾은 이름은 lost에 */
function groupIdsOf(names: string[] | undefined, idx: IGroupIndex, lost: string[]): string[] | undefined {
  if (!names) return undefined;
  const out: string[] = [];
  names.forEach((t) => {
    const g = findGroup(t, idx).group;
    if (g) out.push(g.id.toLowerCase());
    else lost.push(t);
  });
  return out;
}

function skuIdsOf(names: string[] | undefined, skus: ISaSku[], lost: string[]): string[] | undefined {
  if (!names) return undefined;
  const out: string[] = [];
  names.forEach((t) => {
    const s = findSku(t, skus).sku;
    if (s) out.push(s.skuId.toLowerCase());
    else lost.push(t);
  });
  return out;
}

const NO_BASE = "'처음 그룹'·'처음 라이선스' 칸이 없는 엑셀이라";

/**
 * 한 사람의 그룹·라이선스 계획.
 * cells.groups·licenses: 엑셀 칸(undefined = 빈 칸이라 그대로, [] = '-'라 모두 빼기)
 */
export function planAccess(
  u: { id: string } & ILicUser,
  cells: { groups?: string[]; licenses?: string[] },
  data: IAccessData | undefined,
  idx: IGroupIndex | undefined,
  o: IPlanAccessOpts = {}
): IAccessPlanResult {
  const errors: string[] = [];
  const warnings: string[] = [];
  const skipped: AccessKind[] = [];
  const freed: { [k: string]: number } = {};
  const used: { [k: string]: number } = {};
  const out: IAccessChange = { groupsAdd: [], groupsRemove: [], licAdd: [], licRemove: [] };
  const done = (): IAccessPlanResult =>
    errors.length ? { errors, warnings: [], skipped, freed: {}, used: {} } : { access: accessEmpty(out) ? undefined : out, errors, warnings, skipped, freed, used };
  if (cells.groups) {
    if (!data || !idx || data.groupError) skipped.push('groups');
    else if (!data.memberOf[u.id]) errors.push('이 분이 속한 그룹을 읽지 못했습니다. 앱을 닫았다 다시 연 뒤 다시 올려 주세요.');
    else {
      const now = data.memberOf[u.id].map((x) => x.toLowerCase());
      const lost: string[] = [];
      const base = groupIdsOf(o.base && o.base.groups, idx, lost);
      if (lost.length) warnings.push(`'처음 그룹' 칸의 ${lost.map((n) => `'${n}'`).join(', ')}을(를) 찾지 못했습니다(이름이 바뀌었거나 지워진 그룹). 이 그룹은 빼지 않습니다.`);
      if (!base && !cells.groups.length) errors.push(`${NO_BASE} 그룹 칸의 '-'(모두 빼기)는 쓸 수 없습니다. '지금 값을 채운 양식'을 받아 고쳐 올려 주세요.`);
      const want: { [id: string]: IAcctGroup } = {};
      cells.groups.forEach((t) => {
        const f = findGroup(t, idx);
        if (!f.group) {
          errors.push(f.error as string);
          return;
        }
        const g = f.group;
        const block = (o.student ? studentGroupBlock(g, o.noStudentTeams) : undefined) || groupBlock(g, o.mailOk);
        if (block && now.indexOf(g.id.toLowerCase()) < 0) errors.push(block);
        want[g.id.toLowerCase()] = g;
      });
      if (!errors.length) {
        const gone: string[] = [];
        Object.keys(want).forEach((id) => {
          const g = want[id];
          if (now.indexOf(id) >= 0 || !groupManaged(g, o.mailOk)) return;
          // 양식을 받을 때 있었는데 지금 없는 그룹: 그사이 누가 뺀 것이라 다시 넣지 않는다
          if (base && base.indexOf(id) >= 0) {
            gone.push(g.displayName);
            return;
          }
          if (mailRoute(g, o.mailOk)) (out.mailAdd = out.mailAdd || []).push({ id: g.id, name: g.displayName, mail: g.mail as string });
          else out.groupsAdd.push({ id: g.id, name: g.displayName, team: isTeamGroup(g) || undefined });
        });
        if (gone.length) warnings.push(`양식을 받은 뒤 빠진 그룹 ${gone.map((n) => `'${n}'`).join(', ')}은(는) 다시 넣지 않습니다(넣으려면 '처음 그룹' 칸에서 지우고 올리기).`);
        const newer: string[] = [];
        now.forEach((id) => {
          const g = idx.byId[id];
          if (!g || want[id] || !groupManaged(g, o.mailOk)) return;
          // 처음 목록이 없는 엑셀(빈 양식 등)은 넣기만 한다
          if (!base) return;
          // 양식을 받은 뒤 새로 들어간 그룹은 빼지 않는다
          if (base && base.indexOf(id) < 0) {
            newer.push(g.displayName);
            return;
          }
          if (mailRoute(g, o.mailOk)) (out.mailRemove = out.mailRemove || []).push({ id: g.id, name: g.displayName, mail: g.mail as string });
          else out.groupsRemove.push({ id: g.id, name: g.displayName, team: isTeamGroup(g) || undefined });
        });
        if (newer.length) warnings.push(`양식을 받은 뒤 새로 들어간 그룹 ${newer.map((n) => `'${n}'`).join(', ')}은(는) 그대로 둡니다.`);
        if (!cells.groups.length && out.groupsRemove.length + (out.mailRemove || []).length) warnings.push(`그룹 칸이 '-'라 그룹 ${out.groupsRemove.length + (out.mailRemove || []).length}개에서 모두 뺍니다.`);
        if (out.groupsRemove.some((g) => g.team)) warnings.push('Teams 팀에서도 빠집니다(팀 소유자는 그대로).');
        const licGroups = out.groupsRemove.concat(out.mailRemove || []).filter((g) => {
          const full = idx.byId[g.id.toLowerCase()];
          return !!full && !!full.assignedLicenses && full.assignedLicenses.length > 0;
        });
        if (licGroups.length) {
          warnings.push(`${licGroups.map((g) => `'${g.name}'`).join(', ')}은(는) 라이선스를 주는 그룹입니다. 빼면 그 라이선스도 없어질 수 있습니다.`);
          licGroups.forEach((g) => (g.lic = true));
        }
        if ((out.mailAdd || []).length || (out.mailRemove || []).length) warnings.push('메일 그룹은 바꾸기가 끝난 뒤 아래 \'📬 메일 그룹 회원 바꾸기\'에서 바꿉니다.');
        if (o.isMe && (out.groupsRemove.length || (out.mailRemove || []).length))
          errors.push('내 계정은 여기서 그룹을 뺄 수 없습니다(라이선스·앱 설정 폴더 권한을 잃으면 되돌릴 수도 없음). Microsoft 365 관리 센터에서 해 주세요.');
      }
    }
  }
  if (cells.licenses) {
    if (!data || data.skuError) skipped.push('licenses');
    else if (u.licenseAssignmentStates === undefined && (u.assignedLicenses || []).length) errors.push('이 분의 라이선스 상태(직접·그룹)를 읽지 못했습니다. 앱을 닫았다 다시 연 뒤 다시 올려 주세요.');
    else {
      const direct = directLicenses(u);
      const byGroup = groupLicenses(u);
      const lostL: string[] = [];
      const base = skuIdsOf(o.base && o.base.licenses, data.skus, lostL);
      if (lostL.length) warnings.push(`'처음 라이선스' 칸의 ${lostL.map((n) => `'${n}'`).join(', ')}을(를) 찾지 못했습니다. 이 라이선스는 빼지 않습니다.`);
      if (!base && !cells.licenses.length) errors.push(`${NO_BASE} 라이선스 칸의 '-'(모두 빼기)는 쓸 수 없습니다. '지금 값을 채운 양식'을 받아 고쳐 올려 주세요.`);
      const want: { [id: string]: ISaSku } = {};
      const lerr: string[] = [];
      cells.licenses.forEach((t) => {
        const f = findSku(t, data.skus);
        if (!f.sku) lerr.push(f.error as string);
        else want[f.sku.skuId.toLowerCase()] = f.sku;
      });
      errors.push(...lerr);
      if (!errors.length) {
        const left = o.left;
        const goneL: string[] = [];
        Object.keys(want).forEach((id) => {
          if (direct[id] || byGroup.indexOf(id) >= 0) return;
          const s = want[id];
          if (base && base.indexOf(id) >= 0) {
            goneL.push(skuName(s));
            return;
          }
          if (left && (left[id] || 0) - (used[id] || 0) <= 0) {
            errors.push(`라이선스 '${skuName(s)}'이(가) 모자랍니다(학교에 남은 ${Math.max(0, s.enabled - s.consumed)}개를 다른 분이 먼저 씀). 다른 분 라이선스를 빼거나 더 사야 합니다.`);
            return;
          }
          used[id] = (used[id] || 0) + 1;
          out.licAdd.push({ skuId: s.skuId, name: skuName(s) });
        });
        if (goneL.length) warnings.push(`양식을 받은 뒤 빠진 라이선스 ${goneL.map((n) => `'${n}'`).join(', ')}은(는) 다시 주지 않습니다.`);
        const newer: string[] = [];
        Object.keys(direct).forEach((id) => {
          if (want[id] || !base) return;
          const s = data.skus.find((x) => x.skuId.toLowerCase() === id);
          const name = s ? skuName(s) : id;
          if (base && base.indexOf(id) < 0) {
            newer.push(name);
            return;
          }
          out.licRemove.push({ skuId: s ? s.skuId : id, name, disabledPlans: direct[id].length ? direct[id] : undefined });
          // 그룹으로도 받고 있으면 빼도 계속 쓰므로 남는 수가 늘지 않는다
          if (byGroup.indexOf(id) < 0) freed[id] = (freed[id] || 0) + 1;
        });
        if (newer.length) warnings.push(`양식을 받은 뒤 새로 받은 라이선스 ${newer.map((n) => `'${n}'`).join(', ')}은(는) 그대로 둡니다.`);
        if (out.licRemove.length) {
          if (o.isMe) errors.push('내 계정의 라이선스는 여기서 뺄 수 없습니다(빼면 이 앱에 못 들어와 되돌릴 수도 없음). Microsoft 365 관리 센터에서 해 주세요.');
          warnings.push(`라이선스 ${out.licRemove.map((l) => `'${l.name}'`).join(', ')}을(를) 뺍니다. 모두 빼면 30일 뒤 메일·OneDrive 자료가 지워질 수 있습니다.`);
          const still = out.licRemove.filter((l) => byGroup.indexOf(l.skuId.toLowerCase()) >= 0).map((l) => `'${l.name}'`);
          if (still.length) warnings.push(`${still.join(', ')}은(는) 그룹으로도 받고 있어 빼도 계속 쓸 수 있습니다.`);
        }
        if (out.licAdd.length && !String(u.usageLocation || '').trim()) {
          out.usageLocation = DEFAULT_USAGE_LOCATION;
          warnings.push('사용 위치(국가)가 비어 있어 라이선스를 주기 전에 대한민국(KR)으로 정합니다.');
        }
      }
    }
  }
  return done();
}

/** 미리 보기 비교용 문자열(samePlan) */
export function accessKey(a?: IAccessChange): string {
  if (!a) return '';
  const ids = (l: { id?: string; skuId?: string }[]): string =>
    l
      .map((x) => (x.id || x.skuId || '').toLowerCase())
      .sort()
      .join(',');
  return `g+${ids(a.groupsAdd)}|g-${ids(a.groupsRemove)}|l+${ids(a.licAdd)}|l-${ids(a.licRemove)}|${a.usageLocation || ''}|m+${ids(a.mailAdd || [])}|m-${ids(a.mailRemove || [])}`;
}

/** 실행 기록에 넣을 깨끗한 사본(결과 칸 없이) */
export function cloneAccess(a?: IAccessChange): IAccessChange | undefined {
  if (!a) return undefined;
  const g = (l: IGroupRef[]): IGroupRef[] => l.map((x) => ({ id: x.id, name: x.name, team: x.team, lic: x.lic }));
  const s = (l: ILicRef[]): ILicRef[] => l.map((x) => ({ skuId: x.skuId, name: x.name, disabledPlans: x.disabledPlans }));
  const m = (l?: IGroupRef[]): IGroupRef[] | undefined => (l && l.length ? l.map((x) => ({ id: x.id, name: x.name, mail: x.mail })) : undefined);
  return { groupsAdd: g(a.groupsAdd), groupsRemove: g(a.groupsRemove), licAdd: s(a.licAdd), licRemove: s(a.licRemove), usageLocation: a.usageLocation, mailAdd: m(a.mailAdd), mailRemove: m(a.mailRemove) };
}

// ---------------------------------------------------------------- 읽기

type Call = <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]) => Promise<T>;

export const GROUP_SELECT = 'id,displayName,mail,mailEnabled,securityEnabled,groupTypes,membershipRule,onPremisesSyncEnabled,resourceProvisioningOptions,isAssignableToRole,creationOptions,assignedLicenses';

async function pages<V>(call: Call, path: string, scopes?: string[]): Promise<V[]> {
  const out: V[] = [];
  let next: string | undefined = path;
  for (let i = 0; next && i < 100; i++) {
    const page: { value?: V[]; '@odata.nextLink'?: string } = await call('GET', next, undefined, undefined, scopes);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  if (next) throw new Error('그룹이 너무 많아 모두 읽지 못했습니다.');
  return out;
}

async function pool<T>(list: T[], size: number, fn: (x: T) => Promise<void>): Promise<void> {
  let at = 0;
  const worker = async (): Promise<void> => {
    while (at < list.length) await fn(list[at++]);
  };
  await Promise.all(Array.from({ length: Math.min(size, list.length) }, worker));
}

/** 한 계정이 직접 속한 그룹 id */
export async function memberGroupIds(call: Call, userId: string): Promise<string[]> {
  const l = await pages<{ id: string }>(call, `/users/${encodeURIComponent(userId)}/memberOf/microsoft.graph.group?$select=id&$top=999`);
  return l.map((g) => g.id);
}

/** 라이선스(구독) 목록. scopes를 주면 그 권한으로(처음이면 동의 창) */
export async function loadSkuList(call: Call, scopes?: string[]): Promise<ISaSku[]> {
  const r = await call<{ value?: { skuId: string; skuPartNumber: string; consumedUnits?: number; prepaidUnits?: { enabled?: number }; capabilityStatus?: string; appliesTo?: string }[] }>(
    'GET',
    '/subscribedSkus',
    undefined,
    undefined,
    scopes
  );
  return (r.value || [])
    .filter((s) => s.appliesTo !== 'Company' && s.capabilityStatus !== 'Deleted')
    .map((s) => ({ skuId: s.skuId, skuPartNumber: s.skuPartNumber, consumed: s.consumedUnits || 0, enabled: s.capabilityStatus === 'Suspended' ? 0 : (s.prepaidUnits && s.prepaidUnits.enabled) || 0 }));
}

/**
 * 그룹 목록·계정별 그룹·라이선스 목록 읽기. 각각 실패해도 나머지는 읽는다(오류는 groupError·skuError).
 * skuScopes: 라이선스 이름을 읽을 권한(조용히 받을 때는 silentScopes로)
 */
export async function loadAccess(call: Call, userIds: string[], skuScopes?: string[]): Promise<IAccessData> {
  const data: IAccessData = { groups: [], memberOf: {}, skus: [] };
  const err = (e: unknown): string => {
    const m = (e as { message?: string }).message || String(e);
    const st = (e as { status?: number }).status;
    if (st === 401 || st === 403 || /consent|interaction_required|AADSTS65001|login_required|user_cancelled|popup/i.test(m))
      return "권한 동의가 필요합니다. '그룹·라이선스 권한 받기'를 눌러 주세요(처음 한 번은 전역 관리자가 '조직을 대신하여 동의'에 체크).";
    return m;
  };
  await Promise.all([
    (async () => {
      try {
        data.groups = await pages<IAcctGroup>(call, `/groups?$select=${GROUP_SELECT}&$top=999`);
        const ids = userIds.filter((x, i) => !!x && userIds.indexOf(x) === i);
        await pool(ids, 6, async (id) => {
          data.memberOf[id] = await memberGroupIds(call, id);
        });
      } catch (e) {
        data.groupError = err(e);
      }
    })(),
    (async () => {
      try {
        data.skus = await loadSkuList(call, skuScopes);
      } catch (e) {
        data.skuError = err(e);
      }
    })()
  ]);
  return data;
}

/** 양식 '그룹'·'라이선스'·'참고' 칸 값 */
export function accessCells(u: { id: string } & ILicUser, data: IAccessData, idx: IGroupIndex, mailOk?: MailOk): { groups: string; licenses: string; note: string } {
  const notes: string[] = [];
  const mine = (data.memberOf[u.id] || []).map((id) => idx.byId[id.toLowerCase()]).filter((g) => !!g) as IAcctGroup[];
  const sortKo = (a: string, b: string): number => a.localeCompare(b, 'ko');
  const groups = mine.filter((g) => groupManaged(g, mailOk)).map((g) => groupLabel(g, idx)).sort(sortKo);
  const fixed = mine.filter((g) => !groupManaged(g, mailOk)).map((g) => g.displayName).sort(sortKo);
  if (fixed.length) notes.push(`바꿀 수 없는 그룹: ${fixed.join(', ')}`);
  const direct = directLicenses(u);
  const name = (id: string): string => {
    const s = data.skus.find((x) => x.skuId.toLowerCase() === id);
    return s ? licLabel(s, data.skus) : id;
  };
  const lic = Object.keys(direct).map(name).sort(sortKo);
  const viaGroup = groupLicenses(u).filter((id) => !direct[id]).map(name);
  if (viaGroup.length) notes.push(`그룹으로 받은 라이선스: ${viaGroup.join(', ')}`);
  return { groups: groups.join(', '), licenses: lic.join(', '), note: notes.join(' / ') };
}

// ---------------------------------------------------------------- 실행

export interface IAccessRunDeps {
  call: Call;
  /** 조용히 받는 쓰기 권한 */
  scopes: string[];
  test: boolean;
  /** 학생 계정이면 학생을 넣을 수 없는 팀(학교 전체 팀·관리에서 적은 팀)에는 넣지 않는다(넣기 직전 설정을 다시 읽어 본다) */
  student?: boolean;
  /** 화면이 가진 '학생을 넣을 수 없는 팀' id(넣기 직전 다시 읽은 목록과 합친다) */
  noStudentTeams?: readonly string[];
}

/** 학생 계정이면 넣기 직전 금지 팀 목록(아니면 빈 목록) */
async function noStudentFor(deps: IAccessRunDeps, any: boolean): Promise<string[]> {
  return deps.student && any ? latestNoStudentTeamIds(deps.noStudentTeams) : [];
}

const status = (e: unknown): number | undefined => (e as { status?: number }).status;
const msgOf = (e: unknown): string => String((e as { message?: string }).message || '');

/** 그룹·라이선스 오류를 알아들을 말로 */
export function accessError(e: unknown, what: string): string {
  const st = status(e);
  const m = msgOf(e);
  if (st === 403) return `${what}: 권한이 없습니다(로그인한 계정에 사용자 관리자·그룹 관리자·라이선스 관리자 역할이 있는지, 그룹·라이선스 권한에 동의했는지 확인해 주세요).`;
  if (st === 400 && /usage ?location/i.test(m)) return `${what}: 계정의 사용 위치(국가)가 비어 있어 라이선스를 줄 수 없습니다.`;
  if (st === 400 && /enough|available|exceed|CountViolation|quota/i.test(m)) return `${what}: 남은 라이선스가 없습니다.`;
  if (st === 400 && /dependent|depend/i.test(m)) return `${what}: 다른 라이선스가 이 라이선스에 기대고 있어 뺄 수 없습니다.`;
  if (st === 404) return `${what}: 그룹이나 계정을 찾지 못했습니다(그사이 지워졌을 수 있음).`;
  if (st === 401 || /interaction_required|login_required/i.test(m)) return `${what}: 로그인이 만료되었습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.`;
  return `${what}: ${m || '알 수 없는 오류'}`;
}

/** 이미 그 그룹 회원이라는 오류(넣기 성공으로 본다) */
const alreadyMember = (e: unknown): boolean => status(e) === 400 && /already exist|One or more added object references already exist/i.test(msgOf(e));

async function addMember(deps: IAccessRunDeps, gid: string, uid: string): Promise<void> {
  try {
    await deps.call('POST', `/groups/${encodeURIComponent(gid)}/members/$ref`, { '@odata.id': `https://graph.microsoft.com/v1.0/directoryObjects/${uid}` }, undefined, deps.scopes);
  } catch (e) {
    if (!alreadyMember(e)) throw e;
  }
}

async function removeMember(deps: IAccessRunDeps, gid: string, uid: string): Promise<void> {
  try {
    await deps.call('DELETE', `/groups/${encodeURIComponent(gid)}/members/${encodeURIComponent(uid)}/$ref`, undefined, undefined, deps.scopes);
  } catch (e) {
    if (status(e) !== 404) throw e;
  }
}

/** 그룹 소유자인지(빼기 전에 확인: 소유자는 빼지 않는다). 확인 못 하면 'unknown'(빼지 않음) */
async function ownerState(deps: IAccessRunDeps, gid: string, uid: string): Promise<'owner' | 'no' | 'unknown'> {
  try {
    const l = await pages<{ id: string }>(deps.call, `/groups/${encodeURIComponent(gid)}/owners?$select=id&$top=999`);
    return l.some((o) => o.id === uid) ? 'owner' : 'no';
  } catch {
    return 'unknown';
  }
}
const ownerMsg = (name: string, st: 'owner' | 'unknown', undo?: boolean): string =>
  st === 'owner'
    ? `'${name}' 팀의 소유자라 앱에서 ${undo ? '다시 ' : ''}빼지 않았습니다. Teams에서 소유자를 풀고 빼 주세요.`
    : `'${name}' 팀의 소유자인지 확인하지 못해 ${undo ? '다시 ' : ''}빼지 않았습니다. 잠시 뒤 다시 해 주세요.`;

/**
 * assignLicense: 먼저 한 번에 하고, 실패하면 SKU별로 나눠 다시 한다(하나가 남은 수 0 등으로 막혀도 나머지는 되게, E-25).
 * 나눠 할 때는 넣기를 먼저 하고 빼기를 뒤에 한다(중간에 막혀도 라이선스가 하나도 없는 상태가 덜 생기게).
 * 권한·로그인 오류는 나눠도 같으므로 다시 하지 않는다. 돌려주는 값: 실패한 SKU id → 오류
 */
export async function assignLicenses(
  deps: IAccessRunDeps,
  uid: string,
  adds: { skuId: string; disabledPlans?: string[] }[],
  removes: { skuId: string }[]
): Promise<{ [skuId: string]: unknown }> {
  const call = (add: { skuId: string; disabledPlans?: string[] }[], rem: { skuId: string }[]): Promise<unknown> =>
    deps.call(
      'POST',
      `/users/${encodeURIComponent(uid)}/assignLicense`,
      { addLicenses: add.map((l) => ({ skuId: l.skuId, disabledPlans: l.disabledPlans || [] })), removeLicenses: rem.map((l) => l.skuId) },
      undefined,
      deps.scopes
    );
  const failed: { [skuId: string]: unknown } = {};
  try {
    await call(adds, removes);
    return failed;
  } catch (e) {
    const st = status(e);
    if (adds.length + removes.length <= 1 || st === 401 || st === 403 || st === 404) {
      [...adds, ...removes].forEach((l) => (failed[l.skuId] = e));
      return failed;
    }
  }
  for (const l of adds) {
    try {
      await call([l], []);
    } catch (e) {
      failed[l.skuId] = e;
    }
  }
  for (const l of removes) {
    try {
      await call([], [l]);
    } catch (e) {
      failed[l.skuId] = e;
    }
  }
  return failed;
}

export interface IAccessRunOut {
  /** 하나라도 성공(테스트면 simulated) */
  any: boolean;
  /** 하나라도 실패 */
  failed: boolean;
  /** 403이 있었음 */
  rights: boolean;
}

/**
 * 한 사람의 그룹·라이선스 바꾸기: 그룹 넣기 → 라이선스(넣기·빼기 한 번에) → 그룹 빼기.
 * 넣기를 먼저 해 중간에 멈춰도 '빠지기만 한' 상태가 덜 생기게 한다. 결과는 a의 각 항목 r·err에 적는다.
 * 사용 위치(usageLocation)는 부서 등과 함께 PATCH로 먼저 넣는다(accountSync).
 */
export async function runAccess(deps: IAccessRunDeps, uid: string, a: IAccessChange): Promise<IAccessRunOut> {
  const out: IAccessRunOut = { any: false, failed: false, rights: false };
  const fail = (x: { r?: string; err?: string }, e: unknown, what: string): void => {
    x.r = 'fail';
    x.err = accessError(e, what);
    out.failed = true;
    if (status(e) === 403) out.rights = true;
  };
  if (deps.test) {
    [...a.groupsAdd, ...a.groupsRemove, ...a.licAdd, ...a.licRemove].forEach((x) => (x.r = x.r === 'fail' ? 'fail' : 'simulated'));
    out.any = true;
    return out;
  }
  const noStudent = await noStudentFor(deps, a.groupsAdd.length > 0);
  for (const g of a.groupsAdd) {
    if (deps.student && isNoStudentGroup(g.id, noStudent)) {
      g.r = 'fail';
      g.err = noStudentGroupText(g.name);
      out.failed = true;
      continue;
    }
    try {
      await addMember(deps, g.id, uid);
      g.r = 'ok';
      out.any = true;
    } catch (e) {
      fail(g, e, `'${g.name}' 그룹에 넣기`);
    }
  }
  const adds = a.licAdd.filter((l) => l.r !== 'fail');
  if (adds.length < a.licAdd.length) out.failed = true;
  if (adds.length || a.licRemove.length) {
    const bad = await assignLicenses(
      deps,
      uid,
      adds.map((l) => ({ skuId: l.skuId, disabledPlans: [] })),
      a.licRemove
    );
    adds.forEach((l) => (bad[l.skuId] !== undefined ? fail(l, bad[l.skuId], `'${l.name}' 라이선스 주기`) : ((l.r = 'ok'), (out.any = true))));
    a.licRemove.forEach((l) => (bad[l.skuId] !== undefined ? fail(l, bad[l.skuId], `'${l.name}' 라이선스 빼기`) : ((l.r = 'ok'), (out.any = true))));
  }
  for (const g of a.groupsRemove) {
    if (g.team) {
      const st = await ownerState(deps, g.id, uid);
      if (st !== 'no') {
        g.r = 'fail';
        g.err = ownerMsg(g.name, st);
        out.failed = true;
        continue;
      }
    }
    try {
      await removeMember(deps, g.id, uid);
      g.r = 'ok';
      out.any = true;
    } catch (e) {
      fail(g, e, `'${g.name}' 그룹에서 빼기`);
    }
  }
  return out;
}

export interface IAccessUndoOut {
  ok: number;
  fail: number;
  none: number;
  simulated: number;
  notes: string[];
}

/**
 * 되돌리기: 넣은 그룹은 빼고, 뺀 그룹은 다시 넣고, 준 라이선스는 빼고, 뺀 라이선스는 꺼 둔 기능까지 그대로 다시 준다.
 * 지금 상태가 이미 바꾸기 전과 같으면(그사이 누가 되돌림) 건드리지 않는다. 이미 되돌린 항목(u='ok')은 다시 하지 않는다.
 */
export async function undoAccess(
  deps: IAccessRunDeps,
  uid: string,
  a: IAccessChange,
  now: { groups: string[]; user: ILicUser } | undefined,
  simulate: boolean,
  /** 끝나지 않은 기록: 결과가 없는 항목도 지금 상태를 보고 되돌린다 */
  unknown?: boolean
): Promise<IAccessUndoOut> {
  const out: IAccessUndoOut = { ok: 0, fail: 0, none: 0, simulated: 0, notes: [] };
  const todo = <X extends { r?: string; u?: string }>(l: X[]): X[] =>
    l.filter((x) => (x.r === 'ok' || x.r === 'simulated' || (unknown && !x.r)) && x.u !== 'ok' && x.u !== 'simulated');
  const gAdd = todo(a.groupsAdd);
  const gRem = todo(a.groupsRemove);
  const lAdd = todo(a.licAdd);
  const lRem = todo(a.licRemove);
  const all = [...gAdd, ...gRem, ...lAdd, ...lRem];
  if (!all.length) return out;
  if (simulate || all.every((x) => x.r === 'simulated')) {
    all.forEach((x) => (x.u = 'simulated'));
    out.simulated = all.length;
    return out;
  }
  if (!now) {
    all.forEach((x) => (x.u = 'fail'));
    out.fail = all.length;
    out.notes.push('지금 그룹·라이선스를 읽지 못해 되돌리지 못했습니다.');
    return out;
  }
  const member = (gid: string): boolean => now.groups.some((x) => x.toLowerCase() === gid.toLowerCase());
  const direct = directLicenses(now.user);
  for (const g of gAdd) {
    if (!member(g.id)) {
      g.u = 'none';
      out.none++;
      continue;
    }
    if (g.team) {
      const st = await ownerState(deps, g.id, uid);
      if (st !== 'no') {
        g.u = 'fail';
        out.fail++;
        out.notes.push(ownerMsg(g.name, st, true));
        continue;
      }
    }
    try {
      await removeMember(deps, g.id, uid);
      g.u = 'ok';
      out.ok++;
    } catch (e) {
      g.u = 'fail';
      out.fail++;
      out.notes.push(accessError(e, `'${g.name}' 그룹에서 다시 빼기`));
    }
  }
  const addBack = lRem.filter((l) => !direct[l.skuId.toLowerCase()]);
  const takeBack = lAdd.filter((l) => !!direct[l.skuId.toLowerCase()]);
  lRem.filter((l) => addBack.indexOf(l) < 0).forEach((l) => {
    l.u = 'none';
    out.none++;
  });
  lAdd.filter((l) => takeBack.indexOf(l) < 0).forEach((l) => {
    l.u = 'none';
    out.none++;
  });
  if (addBack.length || takeBack.length) {
    const bad = await assignLicenses(deps, uid, addBack, takeBack);
    [...addBack, ...takeBack].forEach((l) => {
      if (bad[l.skuId] === undefined) {
        l.u = 'ok';
        out.ok++;
        return;
      }
      l.u = 'fail';
      out.fail++;
      out.notes.push(accessError(bad[l.skuId], `'${l.name}' 라이선스 되돌리기`));
    });
  }
  // 라이선스를 주려고 넣은 사용 위치(국가)는 되돌리지 않는다(지워도 되는지 앱이 알 수 없음, E-26)
  if (a.usageLocation && lAdd.some((l) => l.u === 'ok'))
    out.notes.push(`라이선스를 주려고 넣은 사용 위치(국가: ${a.usageLocation})는 그대로 두었습니다. 필요하면 Microsoft 365 관리 센터에서 바꿔 주세요.`);
  const noStudent = await noStudentFor(deps, gRem.length > 0);
  for (const g of gRem) {
    if (member(g.id)) {
      g.u = 'none';
      out.none++;
      continue;
    }
    if (deps.student && isNoStudentGroup(g.id, noStudent)) {
      g.u = 'none';
      out.none++;
      out.notes.push(`다시 넣지 않음: ${noStudentGroupText(g.name)}`);
      continue;
    }
    try {
      await addMember(deps, g.id, uid);
      g.u = 'ok';
      out.ok++;
    } catch (e) {
      g.u = 'fail';
      out.fail++;
      out.notes.push(accessError(e, `'${g.name}' 그룹에 다시 넣기`));
    }
  }
  return out;
}

/** 바뀌는 내용 한 줄씩(미리 보기·기록) */
export function accessLines(a?: IAccessChange): { label: string; add: string[]; remove: string[] }[] {
  if (!a) return [];
  const out: { label: string; add: string[]; remove: string[] }[] = [];
  if (a.groupsAdd.length || a.groupsRemove.length) out.push({ label: '그룹', add: a.groupsAdd.map((g) => g.name), remove: a.groupsRemove.map((g) => g.name) });
  if ((a.mailAdd || []).length || (a.mailRemove || []).length)
    out.push({ label: '메일 그룹(자동 실행기)', add: (a.mailAdd || []).map((g) => g.name), remove: (a.mailRemove || []).map((g) => g.name) });
  if (a.licAdd.length || a.licRemove.length) out.push({ label: '라이선스', add: a.licAdd.map((l) => l.name), remove: a.licRemove.map((l) => l.name) });
  return out;
}
