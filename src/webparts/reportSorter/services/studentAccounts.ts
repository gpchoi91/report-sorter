import { IStudent } from './classify';
import { INyStudent } from './newYear';

/**
 * 관리 › 새 학년도·학생 자료 › 학생 계정(M365): 새 학년도 학생 명단으로
 *  1) 신입생(못 찾은 학생) 계정 만들기(이름·학생 구분·사용 위치·라이선스·반 그룹)
 *  2) 재학생 계정 주소(UPN·기본 메일) 바꾸기: 26_10101@… → 27_20101@…(같은 계정, 옛 주소는 별칭으로 남음)
 *  3) 반 그룹(1학년 1반 등) 학생 회원 넣고 빼기
 *  4) (선택) 학교 대표 비밀번호로 초기화 + 첫 로그인 때 바꾸기
 * 이 파일은 계획(미리 보기)을 만드는 순수 함수. 실제 바꾸기·되돌리기는 studentAccountsApply.ts.
 *
 * 원칙
 *  - 학생 계정 모양(숫자로 시작)이 아닌 그룹 회원(선생님 등)은 건드리지 않는다
 *  - 새 명단에 없는 학년의 그룹은 건드리지 않는다(한 학년만 올린 경우)
 *  - 애매하면(같은 이름 여럿, 두 학생이 한 계정, 새 주소를 다른 계정이 씀) 자동으로 하지 않고 목록에 남긴다
 *  - 대표 비밀번호는 어디에도 저장하지 않는다(실행할 때만 입력)
 */

export interface IDirStudent {
  id: string;
  userPrincipalName: string;
  displayName: string;
  mail?: string;
  department?: string;
  accountEnabled?: boolean;
  usageLocation?: string;
  /** 메일 주소·별칭(smtp:…). 옛 주소는 주소를 바꾼 뒤에도 그 계정 별칭으로 남는다 */
  proxyAddresses?: string[];
  /** 학교 서버(온프레미스 AD)에서 동기화되는 계정: 클라우드에서 주소를 바꿀 수 없다 */
  onPremisesSyncEnabled?: boolean;
  /** 지금 계정에 있는 라이선스(구독 id) */
  assignedLicenses?: { skuId: string }[];
  createdDateTime?: string;
}

export interface ISaGroup {
  id: string;
  displayName: string;
  mail?: string;
  mailEnabled?: boolean;
  securityEnabled?: boolean;
  groupTypes?: string[];
  membershipRule?: string;
  onPremisesSyncEnabled?: boolean;
  /** 'Team'이 있으면 Teams 팀에 연결된 그룹 */
  resourceProvisioningOptions?: string[];
}
/** Teams 팀에 연결된 그룹인지 */
export const isTeamGroup = (g: ISaGroup): boolean => (g.resourceProvisioningOptions || []).indexOf('Team') >= 0;

/** 그룹 이름에서 학년·반을 읽는다('1학년 1반', '1-1', '2026 1학년 01반', '1_1반') */
export function classOfGroupName(name: string): { grade: number; cls: number } | undefined {
  const s = String(name || '');
  let m = /(?:^|\D)([1-3])\s*학년\s*0?(\d{1,2})\s*반/.exec(s);
  if (!m) m = /(?:^|[^\d])([1-3])\s*[-_]\s*0?(\d{1,2})(?:\s*반)?(?:[^\d-]|$)/.exec(s);
  if (!m) return undefined;
  const grade = Number(m[1]);
  const cls = Number(m[2]);
  if (!(cls >= 1 && cls <= 20)) return undefined;
  return { grade, cls };
}

/** Graph로 회원을 바꿀 수 없는 그룹이면 그 이유: 배포 목록·메일 사용 보안 그룹(Exchange에서만), 동적 그룹(규칙), 온프레미스 동기화 그룹 */
export function groupProblem(g: ISaGroup): string | undefined {
  const types = g.groupTypes || [];
  if (types.indexOf('DynamicMembership') >= 0 || g.membershipRule) return `'${g.displayName}'은 동적 그룹(규칙으로 회원이 정해짐)이라 앱에서 회원을 바꾸지 않습니다.`;
  if (g.onPremisesSyncEnabled) return `'${g.displayName}'은 학교 서버(온프레미스)에서 동기화되는 그룹이라 앱에서 바꿀 수 없습니다.`;
  if (types.indexOf('Unified') >= 0) return undefined;
  if (g.securityEnabled && !g.mailEnabled) return undefined;
  return `'${g.displayName}'은 메일 그룹(배포 목록)이라 앱에서 회원을 바꿀 수 없습니다. Exchange 관리 센터에서 바꿔 주세요.`;
}
export const groupEditable = (g: ISaGroup): boolean => !groupProblem(g);

export const classKey = (g: number, c: number): string => `${g}-${c}`;

/** 반 → 그룹 자동 찾기. 한 반에 그룹이 여럿이면 candidates로 남겨 관리자가 고른다 */
export function matchGroups(groups: ISaGroup[]): { [k: string]: ISaGroup[] } {
  const out: { [k: string]: ISaGroup[] } = {};
  groups.forEach((g) => {
    const c = classOfGroupName(g.displayName);
    if (!c) return;
    const k = classKey(c.grade, c.cls);
    (out[k] = out[k] || []).push(g);
  });
  return out;
}

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const normKey = (s: string): string => String(s || '').replace(/[\s_·.()]/g, '').toLowerCase();
const nameKey = (s: string): string => String(s || '').replace(/\s/g, '').replace(/\(.*?\)/g, '');
/** 표시 이름에서 학번·주소 앞부분(10101, 26_10101)을 뺀 이름(이름 속 '김민준2' 같은 숫자는 남김) */
const dispName = (s: string): string => nameKey(String(s || '').replace(/(?:\d{2}_)?\d{5}/g, ''));

/** 학생 계정 주소 규칙: {학년도 뒤 두 자리}_{학번}@{도메인} */
export function targetUpn(year: number, id: string, domain: string): string {
  return `${String(year % 100).padStart(2, '0')}_${id}@${domain}`.toLowerCase();
}

/** 계정 주소 앞부분의 학번(26_10101 → 10101, 10101 → 10101) */
export function idOfUpn(upn: string): string | undefined {
  const m = /^(?:\d{2}_)?(\d{3,5})@/.exec(lower(upn));
  return m ? m[1] : undefined;
}

/** 가장 많이 쓰는 학생 계정 도메인(없으면 내 계정 도메인) */
export function guessDomain(students: IStudent[], dir: IDirStudent[], myUpn: string): string {
  const count: { [d: string]: number } = {};
  students
    .map((s) => s.email)
    .concat(dir.map((d) => d.userPrincipalName))
    .forEach((m) => {
      const d = lower(m).split('@')[1];
      if (d) count[d] = (count[d] || 0) + 1;
    });
  const best = Object.keys(count).sort((a, b) => count[b] - count[a])[0];
  return best || lower(myUpn).split('@')[1] || '';
}

/** 표시 이름 형식 */
export type NameFormat = 'name' | 'idName';
export function displayNameOf(fmt: NameFormat, id: string, name: string): string {
  return fmt === 'idName' ? `${id} ${name}` : name;
}

/** 지금 학생 계정 표시 이름이 '학번 이름' 꼴이 많은지 보고 형식을 고른다 */
export function guessNameFormat(dir: IDirStudent[]): NameFormat {
  let withId = 0;
  dir.forEach((d) => {
    const id = idOfUpn(d.userPrincipalName);
    if (id && d.displayName.indexOf(id) >= 0) withId++;
  });
  return withId > dir.length / 2 ? 'idName' : 'name';
}

/** 표시 이름 안의 옛 학번을 새 학번으로(없으면 그대로) */
export function renameDisplay(displayName: string, oldId: string | undefined, newId: string): string {
  if (!oldId || oldId === newId) return displayName;
  // 앞뒤가 숫자가 아닌 곳의 옛 학번만(110101 속 10101은 아님)
  for (let i = displayName.indexOf(oldId); i >= 0; i = displayName.indexOf(oldId, i + 1)) {
    const before = i > 0 ? displayName[i - 1] : '';
    const after = displayName[i + oldId.length] || '';
    if (!/\d/.test(before) && !/\d/.test(after)) return displayName.slice(0, i) + newId + displayName.slice(i + oldId.length);
  }
  return displayName;
}

const PREV_ID = ['지난학번', '이전학번', '작년학번', '전학번', '구학번', '지난해학번'].map(normKey);
const PREV_MAIL = ['지난계정', '이전계정', '작년계정', '구계정', '지난메일', '이전메일', '작년메일', '지난이메일', '이전이메일'].map(normKey);

function rawOf(s: INyStudent, keys: string[]): string {
  const raw = s.raw || {};
  // 열 이름 모양(빈칸·밑줄·괄호)이 달라도 찾는다
  const hit = Object.keys(raw).filter((h) => keys.indexOf(normKey(h)) >= 0);
  for (const k of keys) for (const h of hit) if (normKey(h) === k && raw[h]) return String(raw[h]).trim();
  return '';
}
export const prevIdOf = (s: INyStudent): string => {
  const v = rawOf(s, PREV_ID).replace(/\s/g, '');
  return /^\d{5}$/.test(v) ? v : '';
};
export const prevMailOf = (s: INyStudent): string => {
  const v = lower(rawOf(s, PREV_MAIL));
  return v.indexOf('@') > 0 ? v : '';
};
export const hasPrevColumns = (list: INyStudent[]): { id: boolean; mail: boolean } => ({
  id: list.some((s) => !!rawOf(s, PREV_ID)),
  mail: list.some((s) => !!rawOf(s, PREV_MAIL))
});

export type SaAction = 'keep' | 'rename' | 'create' | 'unmatched' | 'conflict';

export interface ISaStudent {
  grade: number;
  cls: number;
  num: number;
  id: string;
  name: string;
  row: number;
  action: SaAction;
  /** 어떻게 찾았는지(미리 보기 설명) */
  how?: string;
  /** 문제·애매한 이유 */
  why?: string;
  /** 지금 계정(찾은 경우) */
  userId?: string;
  fromUpn?: string;
  fromDisplay?: string;
  toUpn: string;
  toDisplay: string;
  fromDepartment?: string;
  fromMail?: string;
  disabled?: boolean;
  /** 이름만으로 찾음(열·주소 근거 없음) */
  byName?: boolean;
  /** 못 찾아 새로 만드는 2·3학년(전입생) */
  transfer?: boolean;
  /** 같은 이름 등 고를 수 있는 계정(unmatched일 때) */
  candidates?: IDirStudent[];
  /** 학교 서버에서 동기화되는 계정 */
  synced?: boolean;
}

export interface ISaGroupOp {
  grade: number;
  cls: number;
  groupId: string;
  groupName: string;
  /** 넣을 학생: 계정 id(있으면) 또는 만들 계정 주소 */
  add: { userId?: string; upn: string; name: string }[];
  remove: { userId: string; upn: string; name: string }[];
}

export interface ISaGraduate {
  userId: string;
  upn: string;
  displayName: string;
}

export interface ISaPlan {
  year: number;
  domain: string;
  students: ISaStudent[];
  groups: ISaGroupOp[];
  /** 그룹을 못 찾았거나 앱에서 바꿀 수 없는 반 */
  groupIssues: { grade: number; cls: number; text: string }[];
  /** 지금 명단·디렉터리에는 있지만 새 명단에 없는 학생 계정(졸업·전출 예상, 지우지 않음) */
  leaving: ISaGraduate[];
  /** 새 명단에 있는 학년(그 학년 그룹만 건드림) */
  grades: number[];
}

export interface ISaPlanInput {
  year: number;
  domain: string;
  nameFormat: NameFormat;
  /** 새 학년도 학생 명단 */
  list: INyStudent[];
  /** 지금(지난 학년도) 앱 명단 */
  current: IStudent[];
  /** 디렉터리의 학생 계정(숫자로 시작하는 계정) */
  dir: IDirStudent[];
  /** 반 → 쓸 그룹(관리자가 고른 것). 없으면 그 반 그룹 작업 없음 */
  groupOf: { [k: string]: ISaGroup | undefined };
  /** 반 그룹의 지금 회원(학생 계정 모양만 넘겨도 되고, 다 넘기면 여기서 거름) */
  members: { [groupId: string]: { id: string; userPrincipalName: string; displayName?: string }[] };
  /** 관리자가 직접 고른 연결(새 학번 → 계정 id, 'new' = 새로 만들기, 'skip' = 하지 않음) */
  manual?: { [id: string]: string };
  /** 못 찾은 2·3학년 학생도 새 계정 만들기(전입생). 같은 이름 후보가 있는 학생은 만들지 않음 */
  createUnmatched?: boolean;
  /** 앱 명단이 이미 새 학년도로 바뀜(명단으로 지난해 학생을 찾지 않음) */
  rosterIsNew?: boolean;
  /** 하지 않을 엑셀 줄(전출·자퇴·휴학 등으로 적힌 줄) */
  excludeRows?: number[];
  /** 이름으로만 찾은 2·3학년도 바꾸기(기본: 바꾸지 않고 '못 찾음'에 후보로 남김) */
  acceptByName?: boolean;
}

/** 학생 계정 모양: 학번(3~5자리) 또는 '학년도2자리_학번'으로 시작하는 주소(숫자로 시작하는 교직원 계정은 아님) */
export const isStudentUpn = (upn: string): boolean => /^(?:\d{2}_)?\d{3,5}@/.test(lower(upn));

export function buildPlan(input: ISaPlanInput): ISaPlan {
  const { year, domain, list, current } = input;
  // 다른 도메인(교육청 공용 등) 계정은 보지 않는다
  const dir = domain ? input.dir.filter((d) => lower(d.userPrincipalName).endsWith(`@${lower(domain)}`)) : input.dir;
  const manual = input.manual || {};
  const byUpn: { [u: string]: IDirStudent } = {};
  const byIdKey: { [id: string]: IDirStudent } = {};
  /** 다른 계정의 별칭(옛 주소)으로 남아 있는 주소 → 그 계정 */
  const byAlias: { [u: string]: IDirStudent } = {};
  dir.forEach((d) => {
    byUpn[lower(d.userPrincipalName)] = d;
    byIdKey[d.id] = d;
    (d.proxyAddresses || []).forEach((x) => {
      const a = lower(x).replace(/^smtp:/, '');
      if (a && a !== lower(d.userPrincipalName)) byAlias[a] = d;
    });
  });
  const curById: { [id: string]: IStudent } = {};
  current.forEach((s) => (curById[`${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`] = s));
  const dirOfMail = (m: string): IDirStudent | undefined => (m ? byUpn[lower(m)] : undefined);

  const prevPrefix = `${String((year - 1) % 100).padStart(2, '0')}_`;
  const excluded: { [row: number]: boolean } = {};
  (input.excludeRows || []).forEach((r) => (excluded[r] = true));
  /** 표시 이름(숫자 뺀 것)에 한글 이름이 있으면 그 이름과 맞는지. 한글이 없으면(학번만) 비교하지 않음 */
  const nameOk = (d: IDirStudent, name: string): boolean => {
    const dn = dispName(d.displayName);
    // 한글 이름이 없으면(학번만) 비교할 수 없어 통과. 있으면 정확히 같아야 함('김민'≠'김민준')
    return !/[가-힣]/.test(dn) || (!!nameKey(name) && dn === nameKey(name));
  };
  const sameName = (d: IDirStudent, name: string): boolean => dispName(d.displayName) === nameKey(name);

  const mk = (s: INyStudent): ISaStudent => ({
    grade: s.grade,
    cls: s.cls,
    num: s.num,
    id: s.id,
    name: s.name,
    row: s.row,
    action: 'unmatched',
    toUpn: targetUpn(year, s.id, domain),
    toDisplay: displayNameOf(input.nameFormat, s.id, s.name)
  });
  const found = (base: ISaStudent, d: IDirStudent, how: string, byName?: boolean): ISaStudent => ({
    ...base,
    action: lower(d.userPrincipalName) === base.toUpn ? 'keep' : 'rename',
    how,
    byName: byName || undefined,
    userId: d.id,
    fromUpn: d.userPrincipalName,
    fromDisplay: d.displayName,
    fromDepartment: d.department,
    fromMail: d.mail,
    toDisplay: renameDisplay(d.displayName, idOfUpn(d.userPrincipalName), base.id),
    disabled: d.accountEnabled === false,
    synced: d.onPremisesSyncEnabled || undefined
  });
  const mismatch = (base: ISaStudent, d: IDirStudent, via: string): ISaStudent => ({
    ...base,
    action: 'conflict',
    why: `${via}로 찾은 계정 ${d.userPrincipalName}은 '${d.displayName}'이라 이름이 다릅니다.`,
    candidates: [d]
  });

  // 1단계: 열·주소로 확실히 찾기. 못 찾으면 undefined(2단계 이름 찾기로)
  const strong = (s: INyStudent): ISaStudent | undefined => {
    const base = mk(s);
    const man = manual[s.id];
    if (man === 'skip') return { ...base, action: 'unmatched', why: '하지 않음으로 고름' };
    if (man === 'new') return { ...base, action: 'create', how: '새로 만들기로 고름' };
    if (man && byIdKey[man]) return found(base, byIdKey[man], '직접 고름');
    if (excluded[s.row]) return { ...base, action: 'unmatched', why: '명단에 전출·자퇴·휴학 등으로 적혀 있어 하지 않습니다(계속하려면 직접 고르세요).' };
    const already = byUpn[base.toUpn];
    const alreadyOk = (): ISaStudent | undefined => (already ? (nameOk(already, s.name) ? found(base, already, '이미 새 주소') : mismatch(base, already, '새 주소')) : undefined);
    // '지난 계정' 열
    const pm = prevMailOf(s);
    if (pm) {
      const d = dirOfMail(pm);
      if (d) return nameOk(d, s.name) ? found(base, d, "'지난 계정' 열") : mismatch(base, d, "'지난 계정' 열");
      return alreadyOk() || { ...base, why: `'지난 계정' ${pm}을 학교 계정에서 찾지 못했습니다.` };
    }
    // '계정' 열이 지금 있는 다른 계정이면 그 계정(새 학년도 명단에 지금 계정을 적어 오는 경우)
    const em = lower(s.email);
    if (em && em !== base.toUpn && dirOfMail(em)) {
      const d = dirOfMail(em) as IDirStudent;
      return nameOk(d, s.name) ? found(base, d, "'계정' 열") : mismatch(base, d, "'계정' 열");
    }
    // '지난 학번' 열: 주소 규칙(지난 학년도 접두어)으로 바로, 없으면 앱 명단
    const pid = prevIdOf(s);
    if (pid) {
      const byRule = byUpn[targetUpn(year - 1, pid, domain)];
      if (byRule) return nameOk(byRule, s.name) ? found(base, byRule, "'지난 학번' 열") : mismatch(base, byRule, "'지난 학번' 열");
      const c = curById[pid];
      if (c && !input.rosterIsNew && nameKey(c.name) !== nameKey(s.name)) return { ...base, action: 'conflict', why: `'지난 학번' ${pid}는 지금 명단에서 ${c.name} 학생입니다(이름이 다름).` };
      if (c && !input.rosterIsNew && c.email && dirOfMail(c.email)) return found(base, dirOfMail(c.email) as IDirStudent, "'지난 학번' 열");
      return alreadyOk() || { ...base, why: `'지난 학번' ${pid} 학생의 계정을 찾지 못했습니다.` };
    }
    return alreadyOk();
  };
  const first = list.map(strong);
  const used: { [id: string]: boolean } = {};
  first.forEach((r) => {
    if (r && r.userId) used[r.userId] = true;
  });

  // 2단계: 이름으로 찾기(이미 다른 학생에게 걸린 계정은 빼고)
  const students: ISaStudent[] = list.map((s, i) => {
    const r = first[i];
    if (r) return r;
    const base = mk(s);
    const free = (d: IDirStudent): boolean => !used[d.id];
    /** 지난 학년도 계정 중 그 학년(학번 첫 자리)·같은 이름 */
    const prevOf = (grade: number): IDirStudent[] =>
      dir.filter((d) => free(d) && lower(d.userPrincipalName).indexOf(prevPrefix) === 0 && (idOfUpn(d.userPrincipalName) || '')[0] === String(grade) && sameName(d, s.name));
    if (s.grade === 1) {
      // 신입생. 다만 지난해 1학년에 같은 이름 계정이 남아 있으면(유급?) 확인
      const rep = prevOf(1);
      if (rep.length) return { ...base, action: 'unmatched', why: `지난해 1학년에 같은 이름 계정이 있습니다(유급생이면 그 계정을, 아니면 새로 만들기를 고르세요).`, candidates: rep };
      return { ...base, action: 'create', how: '신입생' };
    }
    // 한 학년 아래 같은 이름: 학교 계정(주소 규칙) + 앱 명단(명단이 아직 지난 학년도일 때만)
    const cand: IDirStudent[] = prevOf(s.grade - 1);
    if (!input.rosterIsNew)
      current
        .filter((c) => c.grade === s.grade - 1 && nameKey(c.name) === nameKey(s.name) && c.email)
        .forEach((c) => {
          const d = dirOfMail(c.email as string);
          if (d && free(d) && cand.indexOf(d) < 0) cand.push(d);
        });
    if (cand.length === 1) {
      if (input.acceptByName) return found(base, cand[0], `지난해 ${s.grade - 1}학년 같은 이름(이름으로만 찾음)`, true);
      return {
        ...base,
        byName: true,
        why: `지난해 ${s.grade - 1}학년 같은 이름 계정(${cand[0].userPrincipalName})을 이름으로만 찾았습니다. 같은 학생이 맞으면 고르세요(전입·전출로 다른 학생일 수 있음).`,
        candidates: cand
      };
    }
    if (cand.length > 1) return { ...base, why: `지난해 ${s.grade - 1}학년에 같은 이름 계정이 ${cand.length}개라 고르지 못했습니다.`, candidates: cand };
    // 같은 학년(유급)·그 밖의 같은 이름 계정은 후보로만
    const other = dir.filter((d) => free(d) && sameName(d, s.name)).slice(0, 10);
    if (other.length) return { ...base, why: '지난해 한 학년 아래에서 찾지 못했습니다. 같은 이름 계정 중에 맞는 것이 있으면 고르세요(유급·복학생 등).', candidates: other };
    if (input.createUnmatched) return { ...base, action: 'create', how: '못 찾아 새로 만들기(전입생)', transfer: true };
    return { ...base, why: '지난해 계정을 찾지 못했습니다(전입생이면 새로 만들기를 고르세요).' };
  });

  // 두 학생이 한 계정 / 새 주소를 이 학생이 아닌 다른 계정이 이미 씀
  const byUser: { [uid: string]: ISaStudent[] } = {};
  students.forEach((s) => {
    if (s.userId) (byUser[s.userId] = byUser[s.userId] || []).push(s);
  });
  Object.keys(byUser).forEach((uid) => {
    const g = byUser[uid];
    if (g.length > 1)
      g.forEach((s) => {
        s.action = 'conflict';
        s.why = `한 계정(${s.fromUpn})이 ${g.map((x) => `${x.id} ${x.name}`).join(', ')} 학생에 함께 걸렸습니다.`;
      });
  });
  const targets: { [u: string]: ISaStudent[] } = {};
  students.forEach((s) => {
    if (s.action === 'rename' || s.action === 'create') (targets[s.toUpn] = targets[s.toUpn] || []).push(s);
  });
  Object.keys(targets).forEach((u) => {
    if (targets[u].length > 1)
      targets[u].forEach((s) => {
        s.action = 'conflict';
        s.why = `새 주소 ${u}가 여러 학생에게 겹칩니다(학번 중복).`;
      });
  });
  // 이름 없는 경우 대비: 학생 계정이 아닌 계정을 찾았으면 막음(선생님 계정 주소를 바꾸면 안 됨)
  students.forEach((s) => {
    if ((s.action === 'rename' || s.action === 'keep') && s.fromUpn && !isStudentUpn(s.fromUpn)) {
      s.action = 'conflict';
      s.why = `찾은 계정 ${s.fromUpn}이 학생 계정 모양(학번으로 시작)이 아니라 바꾸지 않습니다.`;
    } else if (s.action === 'rename' && s.synced) {
      s.action = 'conflict';
      s.why = `찾은 계정 ${s.fromUpn}은 학교 서버(온프레미스)에서 동기화되는 계정이라 여기서 주소를 바꿀 수 없습니다. 학교 서버에서 바꿔 주세요.`;
    }
  });
  // 새 주소를 다른 계정이 쓰고 있으면 막는다. 그 계정이 이번에 주소를 바꾸더라도 옛 주소는 그 계정 별칭으로 남아
  // (Exchange) 이 학생에게 줄 수 없으므로 꼬리 무는 경우(A→B, B→C)도 미리 막는다(실행 중 반쯤 실패하지 않게)
  const renamingIds: { [uid: string]: boolean } = {};
  students.forEach((s) => {
    if (s.action === 'rename' && s.userId) renamingIds[s.userId] = true;
  });
  /** 막힌 학생 화면에서 그 계정을 고를 수 있게(같은 학생일 수 있음) */
  const candidatesOf = (s: ISaStudent, d: IDirStudent): void => {
    if (!s.candidates) s.candidates = [];
    if (s.candidates.indexOf(d) < 0 && nameOk(d, s.name)) s.candidates.push(d);
  };
  const blockTaken = (): void => {
    students.forEach((s) => {
      if (s.action !== 'rename' && s.action !== 'create') return;
      const owner = byUpn[s.toUpn];
      const alias = byAlias[s.toUpn];
      if (owner && owner.id !== s.userId) {
        s.action = 'conflict';
        s.why = renamingIds[owner.id]
          ? `새 주소 ${s.toUpn}는 지금 ${owner.displayName} 학생 계정 주소입니다. 그 계정 주소를 바꿔도 옛 주소가 별칭으로 남아 이 학생에게 줄 수 없습니다. 관리 센터에서 그 별칭을 지운 뒤 미리 보기를 다시 만들어 주세요.`
          : `새 주소 ${s.toUpn}를 다른 계정(${owner.displayName})이 지금 쓰고 있습니다.`;
        candidatesOf(s, owner);
      } else if (alias && alias.id !== s.userId) {
        s.action = 'conflict';
        s.why = `새 주소 ${s.toUpn}가 다른 계정(${alias.userPrincipalName} ${alias.displayName})의 별칭(옛 주소)으로 남아 있습니다. 관리 센터에서 그 별칭을 지운 뒤 미리 보기를 다시 만들어 주세요.`;
      }
    });
  };
  blockTaken();
  // 같은 학년도로 다시 돌리면 주소가 꼬리를 물 수 있다(A→B, B→C). 순서로 풀고, 돌아 물리면(A→B, B→A) 막는다
  const order = renameOrder(students);
  if (order.cycle.length) {
    order.cycle.forEach((s) => {
      s.action = 'conflict';
      s.why = '두 계정의 주소를 서로 맞바꾸는 경우라 앱에서 하지 못합니다. 관리 센터에서 한쪽을 임시 주소로 먼저 바꿔 주세요.';
    });
  }

  const grades = Array.from(new Set(list.map((s) => s.grade))).sort();
  // ---- 새 명단에 없는 지금 학생(졸업·전출 예상)
  const taken: { [id: string]: boolean } = {};
  students.forEach((s) => {
    if (s.userId) taken[s.userId] = true;
  });
  const leaving: ISaGraduate[] = [];
  current.forEach((c) => {
    const d = c.email ? dirOfMail(c.email) : undefined;
    if (d && !taken[d.id] && grades.indexOf(c.grade + 1) < 0 && c.grade < 3) return; // 다음 학년 명단을 안 올린 학년은 모름
    if (d && !taken[d.id]) {
      taken[d.id] = true;
      leaving.push({ userId: d.id, upn: d.userPrincipalName, displayName: d.displayName });
    }
  });
  // ---- 반 그룹
  const groups: ISaGroupOp[] = [];
  const groupIssues: ISaPlan['groupIssues'] = [];
  const classes = Array.from(new Set(list.map((s) => classKey(s.grade, s.cls))));
  // 새 명단에 있는 학년의 그룹은 반이 사라졌어도(10반 → 9반) 비워야 하므로 groupOf의 모든 반을 본다
  Object.keys(input.groupOf).forEach((k) => {
    if (classes.indexOf(k) < 0 && grades.indexOf(Number(k.split('-')[0])) >= 0) classes.push(k);
  });
  const leftIds: { [id: string]: boolean } = {};
  leaving.forEach((x) => (leftIds[x.userId] = true));
  const matchedIds: { [id: string]: boolean } = {};
  students.forEach((s) => {
    if (s.userId && (s.action === 'keep' || s.action === 'rename')) matchedIds[s.userId] = true;
  });
  const unresolved = students.some((s) => s.action === 'unmatched' || s.action === 'conflict');
  const seen: { [id: string]: number } = {};
  Object.keys(input.groupOf).forEach((k) => {
    const g = input.groupOf[k];
    if (g) seen[g.id] = (seen[g.id] || 0) + 1;
  });
  const dupGroups: { [id: string]: boolean } = {};
  Object.keys(seen).forEach((id) => {
    if (seen[id] > 1) dupGroups[id] = true;
  });
  classes
    .map((k) => k.split('-').map(Number))
    .sort((a, b) => a[0] - b[0] || a[1] - b[1])
    .forEach(([g, c]) => {
      const grp = input.groupOf[classKey(g, c)];
      if (!grp) {
        if (list.some((s) => s.grade === g && s.cls === c)) groupIssues.push({ grade: g, cls: c, text: `${g}학년 ${c}반 그룹을 찾지 못했습니다(그룹 작업 없음).` });
        return;
      }
      const problem = groupProblem(grp);
      if (problem) {
        groupIssues.push({ grade: g, cls: c, text: problem });
        return;
      }
      if (dupGroups[grp.id]) {
        groupIssues.push({ grade: g, cls: c, text: `'${grp.displayName}' 그룹을 여러 반에 골랐습니다. 반마다 다른 그룹을 골라 주세요(이 그룹은 바꾸지 않음).` });
        return;
      }
      const want = students.filter((s) => s.grade === g && s.cls === c && (s.action === 'keep' || s.action === 'rename' || s.action === 'create'));
      const now = (input.members[grp.id] || []).filter((m) => isStudentUpn(m.userPrincipalName));
      const nowIds: { [id: string]: boolean } = {};
      now.forEach((m) => (nowIds[m.id] = true));
      const wantIds: { [id: string]: boolean } = {};
      want.forEach((s) => {
        if (s.userId) wantIds[s.userId] = true;
      });
      // 애매한 학생(못 찾음·겹침)의 지금 계정은 빼지 않는다(나중에 고르면 다시)
      const hold: { [id: string]: boolean } = {};
      students.forEach((s) => {
        if (s.action !== 'conflict' && s.action !== 'unmatched') return;
        if (s.userId) hold[s.userId] = true;
        (s.candidates || []).forEach((d) => (hold[d.id] = true));
      });
      const add = want.filter((s) => !s.userId || !nowIds[s.userId]).map((s) => ({ userId: s.userId, upn: s.toUpn, name: s.name }));
      // 빼는 회원: 이번에 다른 반으로 찾은 학생, 졸업·전출 목록 학생, 또는 못 찾은 학생이 하나도 없을 때만.
      // 못 찾은 학생이 남아 있으면 누구 계정인지 모르는 회원은 그대로 둔다(그 학생이 반 그룹에서 빠지지 않게)
      const removable = (id: string): boolean => !!matchedIds[id] || !!leftIds[id] || !unresolved;
      const remove = now.filter((m) => !wantIds[m.id] && !hold[m.id] && removable(m.id)).map((m) => ({ userId: m.id, upn: m.userPrincipalName, name: m.displayName || m.userPrincipalName }));
      if (add.length || remove.length) groups.push({ grade: g, cls: c, groupId: grp.id, groupName: grp.displayName, add, remove });
    });

  return { year, domain, students, groups, groupIssues, leaving, grades };
}

/** 주소 바꾸기 순서: 새 주소를 지금 쓰는 계정이 먼저 비켜야 한다. 돌아 물리면 cycle */
export function renameOrder(students: ISaStudent[]): { order: ISaStudent[]; cycle: ISaStudent[] } {
  const renames = students.filter((s) => s.action === 'rename');
  const byFrom: { [u: string]: ISaStudent } = {};
  renames.forEach((s) => (byFrom[lower(s.fromUpn)] = s));
  const order: ISaStudent[] = [];
  const state: { [id: string]: 0 | 1 | 2 } = {};
  const cycle: ISaStudent[] = [];
  const visit = (s: ISaStudent, stack: ISaStudent[]): void => {
    if (state[s.id] === 2) return;
    if (state[s.id] === 1) {
      const i = stack.indexOf(s);
      stack.slice(i).forEach((x) => cycle.indexOf(x) < 0 && cycle.push(x));
      return;
    }
    state[s.id] = 1;
    const blocker = byFrom[s.toUpn];
    if (blocker && blocker !== s) visit(blocker, stack.concat(s));
    state[s.id] = 2;
    if (cycle.indexOf(s) < 0) order.push(s);
  };
  renames.forEach((s) => visit(s, []));
  return { order: order.filter((s) => cycle.indexOf(s) < 0), cycle };
}

/** 한 학생만 먼저 해 보기: 그 학생의 계정 작업과 그 학생이 걸린 그룹 넣기·빼기만 남긴다 */
export function restrictPlan(plan: ISaPlan, id: string): ISaPlan {
  const s = plan.students.find((x) => x.id === id);
  if (!s) return { ...plan, students: [], groups: [], leaving: [] };
  const mine = (u: { userId?: string; upn: string }): boolean => (s.userId ? u.userId === s.userId : false) || lower(u.upn) === s.toUpn || (!!s.fromUpn && lower(u.upn) === lower(s.fromUpn));
  const groups = plan.groups
    .map((g) => ({ ...g, add: g.add.filter(mine), remove: g.remove.filter(mine) }))
    .filter((g) => g.add.length || g.remove.length);
  return { ...plan, students: [s], groups, leaving: [] };
}

export interface ISaCounts {
  create: number;
  rename: number;
  keep: number;
  unmatched: number;
  conflict: number;
  groupAdd: number;
  groupRemove: number;
  /** 이름만으로 찾아 주소를 바꾸는 학생 */
  byName: number;
  /** 못 찾아 새로 만드는 2·3학년 */
  transfer: number;
  /** 이름으로만 찾아 '못 찾음'에 남겨 둔 학생(고르거나 '이름으로 찾은 학생도 바꾸기'를 켜야 진행) */
  byNameHeld: number;
}
export function planCounts(p: ISaPlan): ISaCounts {
  const n = (a: SaAction): number => p.students.filter((s) => s.action === a).length;
  return {
    create: n('create'),
    rename: n('rename'),
    keep: n('keep'),
    unmatched: n('unmatched'),
    conflict: n('conflict'),
    groupAdd: p.groups.reduce((t, g) => t + g.add.length, 0),
    groupRemove: p.groups.reduce((t, g) => t + g.remove.length, 0),
    byName: p.students.filter((s) => s.byName && s.action === 'rename').length,
    transfer: p.students.filter((s) => s.transfer && s.action === 'create').length,
    byNameHeld: p.students.filter((s) => s.byName && s.action === 'unmatched').length
  };
}

/** Entra 비밀번호 규칙(8~256자, 대문자·소문자·숫자·기호 중 3가지). 문제가 없으면 undefined */
export function passwordProblem(pw: string): string | undefined {
  if (!pw) return '비밀번호를 입력해 주세요.';
  if (pw.length < 8) return '8자 이상이어야 합니다.';
  if (pw.length > 256) return '256자 이하여야 합니다.';
  if (/\s/.test(pw)) return '빈칸은 쓸 수 없습니다.';
  if (/[^\x21-\x7e]/.test(pw)) return '영문·숫자·기호만 쓸 수 있습니다(한글 불가).';
  const kinds = [/[A-Z]/, /[a-z]/, /\d/, /[^A-Za-z0-9]/].filter((r) => r.test(pw)).length;
  if (kinds < 3) return '대문자·소문자·숫자·기호 중 3가지 이상을 섞어 주세요.';
  return undefined;
}

/** 라이선스(구독) */
export interface ISaSku {
  skuId: string;
  skuPartNumber: string;
  enabled: number;
  consumed: number;
}
const SKU_NAMES: { [k: string]: string } = {
  STANDARDWOFFPACK_STUDENT: 'Office 365 A1 (학생)',
  STANDARDWOFFPACK_IW_STUDENT: 'Office 365 A1 Plus (학생)',
  M365EDU_A1_STUDENT: 'Microsoft 365 A1 (학생)',
  ENTERPRISEPACKPLUS_STUDENT: 'Office 365 A3 (학생)',
  M365EDU_A3_STUDENT: 'Microsoft 365 A3 (학생)',
  M365EDU_A3_STUUSEBNFT: 'Microsoft 365 A3 학생 사용 혜택',
  ENTERPRISEPREMIUM_STUDENT: 'Office 365 A5 (학생)',
  M365EDU_A5_STUDENT: 'Microsoft 365 A5 (학생)',
  STANDARDWOFFPACK_FACULTY: 'Office 365 A1 (교직원)',
  STANDARDWOFFPACK_IW_FACULTY: 'Office 365 A1 Plus (교직원)',
  M365EDU_A3_FACULTY: 'Microsoft 365 A3 (교직원)',
  ENTERPRISEPACKPLUS_FACULTY: 'Office 365 A3 (교직원)'
};
export const skuName = (s: Pick<ISaSku, 'skuPartNumber'>): string => SKU_NAMES[s.skuPartNumber] || s.skuPartNumber;
export const skuLabel = (s: ISaSku): string => `${skuName(s)} · 남은 ${Math.max(0, s.enabled - s.consumed)}개`;
/** 학생용 라이선스를 앞으로 */
export function sortSkus(list: ISaSku[]): ISaSku[] {
  const score = (s: ISaSku): number => (/STUDENT|STUUSE/.test(s.skuPartNumber) ? 0 : /FACULTY/.test(s.skuPartNumber) ? 2 : 1);
  return list.slice().sort((a, b) => score(a) - score(b) || b.enabled - b.consumed - (a.enabled - a.consumed));
}

/** 앱 명단이 이미 올린 새 학년도 명단과 같은지(새 학년도 바꾸기를 먼저 한 경우): 학번·이름이 80% 넘게 같으면 true */
export function rosterLooksNew(list: INyStudent[], current: IStudent[]): boolean {
  if (!list.length || !current.length) return false;
  const key = (g: number, c: number, n: number, name: string): string => `${g}-${c}-${n}-${nameKey(name)}`;
  const cur: { [k: string]: boolean } = {};
  current.forEach((s) => (cur[key(s.grade, s.cls, s.num, s.name)] = true));
  const same = list.filter((s) => cur[key(s.grade, s.cls, s.num, s.name)]).length;
  return same / list.length > 0.8;
}

/** 도메인 칸 검사(문제가 없으면 undefined) */
export function domainProblem(d: string): string | undefined {
  const v = String(d || '').trim();
  if (!v) return '계정 도메인을 적어 주세요.';
  if (!/^[a-z0-9-]+(\.[a-z0-9-]+)+$/i.test(v)) return "도메인 모양이 아닙니다(예: daejin.sen.hs.kr, '@' 없이).";
  return undefined;
}

/** 지금 계정 주소 앞 두 자리(학년도)가 대부분 '고른 학년도 - 1'인지: 학년도를 잘못 골랐는지 알아보기 */
export function yearMismatch(plan: ISaPlan): { expected: string; seen: string } | undefined {
  const exp = `${String((plan.year - 1) % 100).padStart(2, '0')}_`;
  const count: { [p: string]: number } = {};
  plan.students
    .filter((s) => s.action === 'rename' && s.fromUpn)
    .forEach((s) => {
      const m = /^(\d{2}_)/.exec(lower(s.fromUpn));
      const k = m ? m[1] : '(없음)';
      count[k] = (count[k] || 0) + 1;
    });
  const keys = Object.keys(count).sort((a, b) => count[b] - count[a]);
  if (!keys.length || keys[0] === exp) return undefined;
  return { expected: exp, seen: keys[0] };
}
