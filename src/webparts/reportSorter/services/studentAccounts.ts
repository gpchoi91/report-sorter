import { IStudent, allNames } from './classify';
import { INyStudent } from './newYear';
import { formalNameFromNote, sameStudentName, sameStudentNames, studentNameKey } from './studentName';
import { isStudentUpn, studentGroupBlock } from './noStudentGroups';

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
  /** 라이선스를 어떻게 받았는지(assignedByGroup이 있으면 그룹으로 받은 것: 개인에게서 뺄 수 없음) */
  licenseAssignmentStates?: { skuId: string; assignedByGroup?: string }[];
  createdDateTime?: string;
  givenName?: string;
  surname?: string;
  jobTitle?: string;
  officeLocation?: string;
  businessPhones?: string[];
  /** 관리자(매니저, 1.96.0). undefined = 읽지 못함, null = 없음 */
  manager?: ISaPerson | null;
}

/** 학교 계정 한 명(관리자(매니저) 칸을 찾을 때) */
export interface ISaPerson {
  id: string;
  mail?: string | null;
  userPrincipalName?: string | null;
  displayName?: string | null;
  accountEnabled?: boolean | null;
}
/** 관리자 메일(소문자, 없거나 모르면 '') */
export const personMail = (p: ISaPerson | null | undefined): string => (p ? String(p.mail || p.userPrincipalName || '').trim().toLowerCase() : '');
const MANAGER_COL = ['관리자(매니저)', '관리자', '매니저', '상사', '관리자 메일', '매니저 메일', 'manager'].map((x) => String(x).replace(/[\s_·.()]/g, '').toLowerCase());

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
  /** 이 그룹이 회원에게 주는 라이선스(그룹 기반 라이선스) */
  assignedLicenses?: { skuId: string }[] | null;
}

/** 이 라이선스를 그룹으로만 받았는지(직접 받은 것이 함께 있으면 직접으로 봄, 받은 방법을 못 읽었으면 직접으로 봄) */
export function licViaGroupOnly(u: Pick<IDirStudent, 'licenseAssignmentStates'>, skuId: string): boolean {
  const states = u.licenseAssignmentStates || [];
  const k = String(skuId || '').toLowerCase();
  return states.some((t) => String(t.skuId).toLowerCase() === k && !!t.assignedByGroup) && !states.some((t) => String(t.skuId).toLowerCase() === k && !t.assignedByGroup);
}

/** 학생 라이선스를 그룹으로 주는 학교로 보이는지(라이선스 있는 학생 계정의 절반 넘게가 모두 그룹으로만 받음) */
export function groupLicensedSchool(dir: IDirStudent[]): boolean {
  const withLic = dir.filter((u) => (u.assignedLicenses || []).length > 0);
  if (!withLic.length) return false;
  const viaGroup = withLic.filter((u) => (u.assignedLicenses || []).every((l) => licViaGroupOnly(u, l.skuId))).length;
  return viaGroup * 2 > withLic.length;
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

/**
 * 그룹에서 학년·반을 읽는다: 이름('1학년 1반', '1-1') 또는 메일 주소 앞 세 자리(학년 1자리 + 반 2자리: 110@ = 1학년 10반, 101@ = 1학년 1반)
 */
export function classOfGroup(g: Pick<ISaGroup, 'displayName' | 'mail'>): { grade: number; cls: number } | undefined {
  const byName = classOfGroupName(g.displayName);
  if (byName) return byName;
  const m = /^([1-3])(\d{2})@/.exec(String(g.mail || '').trim().toLowerCase());
  if (!m) return undefined;
  const cls = Number(m[2]);
  return cls >= 1 && cls <= 20 ? { grade: Number(m[1]), cls } : undefined;
}

/** 회원을 아예 바꾸지 않는 그룹이면 그 이유: 동적 그룹(규칙), 온프레미스 동기화 그룹 */
export function groupProblem(g: ISaGroup): string | undefined {
  const types = g.groupTypes || [];
  if (types.indexOf('DynamicMembership') >= 0 || g.membershipRule) return `'${g.displayName}'은 동적 그룹(규칙으로 회원이 정해짐)이라 앱에서 회원을 바꾸지 않습니다.`;
  if (g.onPremisesSyncEnabled) return `'${g.displayName}'은 학교 서버(온프레미스)에서 동기화되는 그룹이라 앱에서 바꿀 수 없습니다.`;
  if (groupViaExchange(g) && !g.mail) return `'${g.displayName}'은 메일 그룹인데 메일 주소가 없어 바꾸지 않습니다.`;
  return undefined;
}
/**
 * 메일 그룹(배포 목록)·메일 사용 보안 그룹: Microsoft가 Graph(웹 앱)로 회원을 바꾸지 못하게 막아 두어,
 * 앱은 Exchange PowerShell 명령 파일을 만들고 관리자가 실행한다
 */
export function groupViaExchange(g: ISaGroup): boolean {
  const types = g.groupTypes || [];
  if (types.indexOf('Unified') >= 0) return false;
  return !!g.mailEnabled;
}
/** 앱이 Graph로 바로 회원을 바꿀 수 있는 그룹(Microsoft 365 그룹·보안 그룹) */
export const groupEditable = (g: ISaGroup): boolean => !groupProblem(g) && !groupViaExchange(g);

export const classKey = (g: number, c: number): string => `${g}-${c}`;

/** 반 → 그룹 자동 찾기. 한 반에 그룹이 여럿이면 candidates로 남겨 관리자가 고른다 */
export function matchGroups(groups: ISaGroup[]): { [k: string]: ISaGroup[] } {
  const out: { [k: string]: ISaGroup[] } = {};
  groups.forEach((g) => {
    const c = classOfGroup(g);
    if (!c) return;
    const k = classKey(c.grade, c.cls);
    (out[k] = out[k] || []).push(g);
  });
  return out;
}

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const normKey = (s: string): string => String(s || '').replace(/[\s_·.()]/g, '').toLowerCase();
const nameKey = (s: string): string => {
  const t = String(s || '').replace(/\s/g, '');
  const k = t.replace(/\(.*?\)|（.*?）/g, '').replace(/\[.*?\]/g, '');
  return k || t.replace(/[[\]()（）]/g, '');
};
/** 표시 이름에서 학번·주소 앞부분(10101, 26_10101)을 뺀 이름(이름 속 '김카상2' 같은 숫자는 남김) */
const dispName = (s: string): string =>
  nameKey(
    String(s || '')
      .replace(/(?:\d{2}_)?\d{5}/g, '')
      .replace(/\d+\s*(?:학년|반|번)/g, '')
  );
/** 표시 이름·성 속 'N학년 N반(N번)'을 새 학년·반·번호로(띄어쓰기 모양은 그대로). 없으면 그대로 */
export function reclassText(v: string, g: number, c: number, n: number): string {
  return String(v || '').replace(/(\d)(\s*)학년(\s*)(\d{1,2})(\s*)반(?:(\s*)(\d{1,2})(\s*)번)?/g, (_m, _g, s1, s2, _c, s3, s4, num, s5) =>
    num !== undefined ? `${g}${s1}학년${s2}${c}${s3}반${s4}${n}${s5}번` : `${g}${s1}학년${s2}${c}${s3}반`
  );
}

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
export type NameFormat = 'name' | 'idName' | 'className';
/** 학번(5자리) → 'N학년 N반'·'N번' */
const classOfId = (id: string): { g: number; c: number; n: number } => ({ g: Number(id.slice(0, 1)), c: Number(id.slice(1, 3)), n: Number(id.slice(3, 5)) });
export function displayNameOf(fmt: NameFormat, id: string, name: string): string {
  if (fmt === 'className' && /^\d{5}$/.test(id)) {
    const k = classOfId(id);
    return `[${k.g}학년 ${k.c}반 ${k.n}번]${name}`;
  }
  return fmt === 'idName' ? `${id} ${name}` : name;
}
/** 'className' 형식 학교의 새 계정 성 칸('[N학년 N반]') */
export const classSurnameOf = (id: string): string => {
  const k = classOfId(id);
  return `[${k.g}학년 ${k.c}반]`;
};

/** 지금 학생 계정 표시 이름이 '학번 이름' 꼴이 많은지 보고 형식을 고른다 */
export function guessNameFormat(dir: IDirStudent[]): NameFormat {
  let withId = 0;
  const bracket = dir.filter((d) => /^\[\d\s*학년\s*\d{1,2}\s*반\s*\d{1,2}\s*번\]/.test(String(d.displayName || '').trim())).length;
  if (dir.length && bracket > dir.length / 2) return 'className';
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
/** 표시 이름·성·부서 속 학번과 'N학년 N반 N번'을 모두 새 학번·새 반으로 고친 모양(견줄 때만 씀, 띄어쓰기 무시) */
function newClassForm(v: string, oldId: string | undefined, s: Pick<INyStudent, 'id' | 'grade' | 'cls' | 'num'>): string {
  const t = renameDisplay(v, oldId, s.id);
  const inText = /(?:^|\D)(\d{5})(?!\d)/.exec(t);
  return reclassText(renameDisplay(t, inText ? inText[1] : undefined, s.id), s.grade, s.cls, s.num).replace(/\s/g, '');
}
/**
 * 엑셀 칸의 값이 '지난 학번·지난 반이 든 옛 값'인지: 학번·반만 새것으로 고치면 지금 계정 값과 같은 말일 때.
 * 이미 바꾼 학생을 같은 엑셀로 다시 할 때 옛 값으로 되돌리지 않게 한다(새 학번·새 반으로 적은 값은 선생님이 정한 값으로 봄)
 */
function isOldClassText(v: string, now: string, nowId: string | undefined, prevId: string | undefined, s: Pick<INyStudent, 'id' | 'grade' | 'cls' | 'num'>): boolean {
  const next = newClassForm(v, prevId, s);
  return next !== v.replace(/\s/g, '') && next === newClassForm(now, nowId, s);
}

const PREV_ID = ['지난학번', '이전학번', '작년학번', '전학번', '구학번', '지난해학번'].map(normKey);
// 'MS 계정'으로 이름을 바꾼 머리글(지난 MS 계정 등)과 예전 이름을 모두 읽는다
const PREV_MAIL = ['지난계정', '이전계정', '작년계정', '구계정', '지난ms계정', '이전ms계정', '작년ms계정', '지난메일', '이전메일', '작년메일', '지난이메일', '이전이메일'].map(normKey);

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
const NEW_MAIL = ['새계정', '새계정주소', '새ms계정', '새ms계정주소', '새주소', '새메일', '새로그인주소'].map(normKey);
/** 올린 명단의 '새 계정' 칸(소문자, 아이디만 적으면 학교 도메인을 붙임). 비면 '' */
export const newMailOf = (s: INyStudent, domain: string): string => {
  const v = lower(rawOf(s, NEW_MAIL)).replace(/\s/g, '');
  if (!v) return '';
  return v.indexOf('@') >= 0 ? v : `${v}@${lower(domain)}`;
};
/** '새 계정' 칸 값 문제(없으면 '') */
export function newMailProblem(upn: string, domain: string): string {
  const [local, dom] = upn.split('@');
  if (!local || !dom || upn.split('@').length !== 2) return `'새 계정' ${upn}이 메일 주소 모양이 아닙니다.`;
  if (dom !== lower(domain)) return `'새 계정' ${upn}의 도메인이 학생 계정 도메인(@${lower(domain)})과 다릅니다.`;
  if (!/^(?:\d{2}_)?\d{3,5}$/.test(local)) return `'새 계정' ${upn}이 학생 계정 모양(예: 26_20305@${lower(domain)} 또는 20305@${lower(domain)})이 아닙니다. 앱은 이 모양으로 학생 계정을 알아봅니다.`;
  if (!/^[a-z0-9][a-z0-9._-]*$/.test(local) || /\.\.|\.$/.test(local) || local.length > 64) return `'새 계정' ${upn}에 쓸 수 없는 글자가 있습니다(영문 소문자·숫자·밑줄·점·빼기만).`;
  return '';
}
/** 명단 이름이 없는 양식(1.94: '이름' 칸 없이 성·이름(성 빼고)·표시 이름만)에서 학생 이름 만들기.
 *  성·이름이 한글이면 성+이름, 아니면 표시 이름에서 학번·[…]·(…)를 뺀 한글, 그래도 없으면 이름(성 빼고)·성, 모두 비면 표시 이름의 영문 이름 */
export function rosterNameOf(surname: string, given: string, display: string): string {
  const sn = String(surname || '').replace(/\s/g, '');
  const gn = String(given || '').replace(/\s/g, '');
  // 표시 이름이 있으면 그 이름이 먼저(계정과 맞춰 볼 때 표시 이름을 보므로, '김카상2' 같은 구분 숫자도 그대로)
  const dt = String(display || '')
    .replace(/\[.*?\]|\(.*?\)|（.*?）/g, ' ')
    .replace(/(?:\d{2}_)?\d{5}/g, ' ')
    .replace(/\d+\s*(학년|반|번)/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const dn = dt.replace(/\s/g, '');
  // 표시 이름 괄호 속 학적 표시(전출·휴학 등)는 남겨 명단 읽기에서 알아보게
  const st = /[(（]\s*(전출|전학|자퇴|휴학|퇴학|유예|면제|제적)\s*[)）]/.exec(String(display || ''));
  if (/[가-힣]/.test(dn)) return st ? `${dn}(${st[1]})` : dn;
  if (/^[가-힣]{1,2}$/.test(sn) && /^[가-힣]{1,4}$/.test(gn)) return gn.indexOf(sn) === 0 && gn.length >= 3 ? gn : sn + gn;
  if (gn || sn) return gn || sn;
  // 성·이름이 모두 비면 표시 이름에 적힌 영문 등의 이름(외국 이름 학생). 학번만 적은 표시 이름은 이름이 아니다
  if (!/[A-Za-z\u00c0-\u024f\u0400-\u04ff\u3040-\u30ff\u3400-\u9fff]/.test(dt)) return '';
  return st ? `${dt}(${st[1]})` : dt;
}
export const prevMailOf = (s: INyStudent): string => {
  const v = lower(rawOf(s, PREV_MAIL));
  return v.indexOf('@') > 0 ? v : '';
};
const GROUP_COL = ['반그룹', '그룹', '반그룹메일', '그룹메일', '메일그룹'].map(normKey);
const EXTRA_COL = ['추가그룹', '더넣을그룹', '추가그룹메일', '다른그룹'].map(normKey);
/** 올린 명단의 '추가 그룹' 칸(여러 그룹: 쉼표·줄바꿈·세미콜론으로 나눔) */
export const extraColOf = (s: INyStudent): string[] =>
  rawOf(s, EXTRA_COL)
    .split(/[,;\n]+/)
    .map((x) => x.trim())
    .filter((x) => !!x);
const LIC_COL = ['라이선스', '라이센스', 'license', '라이선스이름'].map(normKey);
/** 올린 명단의 '반 그룹' 칸(비면 '') */
export const groupColOf = (s: INyStudent): string => rawOf(s, GROUP_COL);
/** 올린 명단의 '라이선스' 칸(비면 '') */
export const licColOf = (s: INyStudent): string => rawOf(s, LIC_COL);

/** 계정 정보 칸(1.93.0): 성·이름(성 빼고)·표시 이름·직함·부서·사무실·사무실 전화. 비우면 그대로(표시 이름·부서는 앱이 정한 값) */
export type SaProfileField = 'surname' | 'givenName' | 'displayName' | 'jobTitle' | 'department' | 'officeLocation' | 'businessPhones';
export const SA_PROFILE_FIELDS: SaProfileField[] = ['surname', 'givenName', 'displayName', 'jobTitle', 'department', 'officeLocation', 'businessPhones'];
export const SA_PROFILE_LABEL: Record<SaProfileField, string> = {
  surname: '성',
  givenName: '이름(성 빼고)',
  displayName: '표시 이름',
  jobTitle: '직함',
  department: '부서',
  officeLocation: '사무실',
  businessPhones: '사무실 전화'
};
/** Microsoft 365가 받는 최대 글자 수 */
export const SA_PROFILE_MAX: Record<SaProfileField, number> = { surname: 64, givenName: 64, displayName: 256, jobTitle: 128, department: 64, officeLocation: 128, businessPhones: 64 };
const PROFILE_COL: Record<SaProfileField, string[]> = {
  surname: ['성', '성씨'].map(normKey),
  givenName: ['이름(성 빼고)', '이름(성 제외)', '성 뺀 이름', '이름만'].map(normKey),
  displayName: ['표시 이름', '표시이름', '표시명'].map(normKey),
  jobTitle: ['직함', '직책', '직위'].map(normKey),
  department: ['부서', '소속 부서'].map(normKey),
  officeLocation: ['사무실', '사무실 위치'].map(normKey),
  businessPhones: ['사무실 전화', '사무실 전화(내선)', '내선', '내선 번호'].map(normKey)
};
/** 올린 시트에 '이름' 칸이 없고 성·이름(성 빼고)·표시 이름 칸이 있으면 '이름' 칸을 더해 채운 줄(있으면 그대로) */
export function withRosterName(rows: string[][]): string[][] {
  const at = rows.slice(0, 30).findIndex((r) => {
    const k = (r || []).map((x) => normKey(String(x || '')));
    return k.indexOf('학년') >= 0 && k.indexOf('반') >= 0 && k.indexOf('번호') >= 0;
  });
  if (at < 0) return rows;
  const H = rows[at].map((x) => normKey(String(x || '')));
  if (['이름', '성명', '학생명', '학생이름'].some((n) => H.indexOf(n) >= 0)) return rows;
  const col = (keys: string[]): number => H.findIndex((h) => keys.indexOf(h) >= 0);
  const cs = col(PROFILE_COL.surname);
  const cg = col(PROFILE_COL.givenName);
  const cd = col(PROFILE_COL.displayName);
  if (cs < 0 && cg < 0 && cd < 0) return rows;
  const v = (r: string[], c: number): string => (c >= 0 ? String((r || [])[c] || '').trim() : '');
  return rows.map((r, i) => {
    if (i < at) return r;
    if (i === at) return (r || []).concat(['이름']);
    const row = (r || []).slice(0, rows[at].length);
    while (row.length < rows[at].length) row.push('');
    return row.concat([rosterNameOf(v(r, cs), v(r, cg), v(r, cd))]);
  });
}
export type SaProfile = Partial<Record<SaProfileField, string>>;
/** 올린 명단의 계정 정보 칸(적은 칸만) */
export function profileColOf(s: INyStudent): SaProfile {
  const out: SaProfile = {};
  SA_PROFILE_FIELDS.forEach((f) => {
    const v = rawOf(s, PROFILE_COL[f]).replace(/\s+/g, ' ').trim();
    if (v) out[f] = v;
  });
  return out;
}
/** 두 글자 성(이 성으로 시작하는 3~5글자 이름은 두 글자를 성으로) */
const TWO_SURNAMES = ['남궁', '황보', '제갈', '선우', '독고', '사공', '서문', '동방', '어금', '망절', '장곡'];
/** 3글자 이름에서도 두 글자 성으로 보는 성(한 글자 성+이름으로 읽힐 일이 드문 것) */
const TWO_SURNAMES_3 = ['남궁', '제갈', '독고'];
/** 학생 이름을 성·이름으로 나누기. 한글 2~3글자는 첫 글자를 성으로(두 글자 성은 목록대로),
 *  4~5글자는 두 글자 성 목록에 있을 때만 나누고 아니면 비워 둠(외국식 이름 등을 잘못 나누지 않게) */
export function splitKoreanName(name: string): { surname: string; givenName: string } {
  const n = String(name || '').replace(/\s+/g, '').trim();
  if (!/^[가-힣]{2,5}$/.test(n)) return { surname: '', givenName: '' };
  const two = n.slice(0, 2);
  if (n.length >= 4) return TWO_SURNAMES.indexOf(two) >= 0 ? { surname: two, givenName: n.slice(2) } : { surname: '', givenName: '' };
  if (n.length === 3 && TWO_SURNAMES_3.indexOf(two) >= 0) return { surname: two, givenName: n.slice(2) };
  return { surname: n.slice(0, 1), givenName: n.slice(1) };
}

/** 계정 정보 칸의 지우기 표시('-', '–', '없음') */
export const isProfileClear = (v: string): boolean => /^(?:-|–|—|없음)$/.test(String(v || '').trim());
/** 지금 계정의 계정 정보(사무실 전화는 첫 번호) */
export function profileOfDir(d: IDirStudent): Record<SaProfileField, string> {
  const phones = (d.businessPhones || []).filter((x) => !!x);
  const out: Record<SaProfileField, string> = {
    surname: String(d.surname || '').trim(),
    givenName: String(d.givenName || '').trim(),
    displayName: String(d.displayName || '').trim(),
    jobTitle: String(d.jobTitle || '').trim(),
    department: String(d.department || '').trim(),
    officeLocation: String(d.officeLocation || '').trim(),
    businessPhones: String(phones[0] || '').trim()
  };
  // 양식 값과 같은 방식으로 공백 정리(그대로 올렸을 때 '바뀜'으로 잡히지 않게)
  (Object.keys(out) as SaProfileField[]).forEach((f) => (out[f] = out[f].replace(/\s+/g, ' ').trim()));
  return out;
}
/** Graph PATCH·POST 본문(사무실 전화는 목록, 빈 값은 지우기) */
export function profileBody(p: SaProfile): Record<string, unknown> {
  const b: Record<string, unknown> = {};
  (Object.keys(p) as SaProfileField[]).forEach((f) => {
    const v = p[f] || '';
    if (f === 'businessPhones') b.businessPhones = v ? [v] : [];
    else b[f] = v || null;
  });
  return b;
}

/** 계정 정보 바꾸기(이미 있는 계정: 적은 칸 중 지금 값과 다른 것만) */
export interface ISaProfileOp {
  id: string;
  name: string;
  userId: string;
  upn: string;
  before: SaProfile;
  after: SaProfile;
}
/** 라이선스 칸의 '없음'(모두 회수) */
export const LIC_NONE = /^(없음|회수|빼기|없앰|-|—|x|none)$/i;

/** '반 그룹' 칸 값 → 그룹(메일 주소, 주소 앞부분 '110', 그룹 이름 순으로 찾음). 못 찾으면 undefined */
export function findGroupByText(groups: ISaGroup[], text: string): ISaGroup | undefined {
  const v = String(text || '').trim().toLowerCase();
  if (!v) return undefined;
  const byMail = groups.filter((g) => lower(g.mail) === v);
  if (byMail.length === 1) return byMail[0];
  const byLocal = groups.filter((g) => !!g.mail && lower(g.mail).split('@')[0] === v.split('@')[0] && v.indexOf('@') < 0);
  if (byLocal.length === 1) return byLocal[0];
  const byName = groups.filter((g) => normKey(g.displayName) === normKey(v));
  return byName.length === 1 ? byName[0] : undefined;
}

/** '라이선스' 칸 값 → 구독 id 목록. '없음'이면 [], 모르는 이름이 있으면 unknown에 */
export function parseLicenses(text: string, skus: Pick<ISaSku, 'skuId' | 'skuPartNumber'>[]): { ids: string[]; unknown: string[] } {
  const v = String(text || '').trim();
  if (LIC_NONE.test(v)) return { ids: [], unknown: [] };
  const ids: string[] = [];
  const unknown: string[] = [];
  v.split(/[,;\n/]+/)
    .map((x) => x.trim().replace(/\s*·\s*남은\s*\d+개$/, ''))
    .filter((x) => x)
    .forEach((x) => {
      const k = normKey(x);
      const hit = skus.filter((u) => normKey(skuName(u)) === k || normKey(u.skuPartNumber) === k || lower(u.skuId) === lower(x));
      if (hit.length === 1) {
        if (ids.indexOf(hit[0].skuId) < 0) ids.push(hit[0].skuId);
      } else unknown.push(x);
    });
  return { ids, unknown };
}

/** '지난 학번'·'지난 계정' 열 머리글인지(같은 학생을 찾는 데만 쓰고 '학생' 시트에는 넣지 않는 열) */
export const isPrevHeader = (h: string): boolean => PREV_ID.indexOf(normKey(h)) >= 0 || PREV_MAIL.indexOf(normKey(h)) >= 0;
export const hasPrevColumns = (list: INyStudent[]): { id: boolean; mail: boolean } => ({
  id: list.some((s) => !!rawOf(s, PREV_ID)),
  mail: list.some((s) => !!rawOf(s, PREV_MAIL))
});
/**
 * 올린 명단의 '지난 학번'·'지난 계정' 열에 값을 적은 학생이 한 명이라도 있는지(검토 8회차 I2).
 * 빈 양식에는 두 열 머리글이 늘 있으므로 머리글만 있고 모두 비었으면 없는 것으로 본다(이름과 지난 학년으로 찾음)
 */
export const hasPrevValues = (list: INyStudent[]): boolean => {
  const c = hasPrevColumns(list);
  return c.id || c.mail;
};
/** 이 학생 줄의 '지난 학번'·'지난 계정' 칸이 모두 비었는지 */
export const prevBlankOf = (s: INyStudent): boolean => !rawOf(s, PREV_ID) && !rawOf(s, PREV_MAIL);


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
  /** 새 주소를 '새 계정' 칸에서 정함(1.94) */
  customUpn?: boolean;
  /** 같은 이름 등 고를 수 있는 계정(unmatched일 때) */
  candidates?: IDirStudent[];
  /** 학교 서버에서 동기화되는 계정 */
  synced?: boolean;
  /** '반 그룹' 칸으로 정한 그룹(반 그룹 대신) */
  groupOverride?: string;
  /** '추가 그룹' 칸으로 더 넣는 그룹(메일 주소 또는 이름) */
  extraGroups?: string[];
  /** '라이선스' 칸이 있을 때 원하는 라이선스(구독 id). undefined = 바꾸지 않음(새 계정은 화면에서 고른 것) */
  licWant?: string[];
  /** 계정 정보 칸에 적은 값(성·이름·표시 이름·직함·부서·사무실·사무실 전화) */
  profile?: SaProfile;
  /** '관리자(매니저)' 칸: 관리자 메일('' = 지우기), 찾은 계정 id */
  manager?: string;
  managerId?: string;
  managerName?: string;
}

/** 관리자(매니저) 바꾸기(1.96.0). userId가 없으면 이번에 만드는 계정(만든 뒤 정함) */
export interface ISaManagerOp {
  id: string;
  name: string;
  userId?: string;
  upn: string;
  before: string;
  beforeId?: string;
  after: string;
  afterId?: string;
  /** 새 관리자 이름(미리 보기) */
  afterName?: string;
}

/** 라이선스 바꾸기(재학생: 원하는 것만 남김. 새 계정은 만들 때 넣음) */
export interface ISaLicOp {
  id: string;
  name: string;
  userId: string;
  upn: string;
  add: string[];
  remove: string[];
  /** 사용 위치(국가)가 비어 있어 먼저 넣어야 함 */
  noLocation?: boolean;
}

export interface ISaGroupOp {
  grade: number;
  cls: number;
  groupId: string;
  groupName: string;
  /** 넣을 학생: 계정 id(있으면) 또는 만들 계정 주소 */
  add: { userId?: string; upn: string; name: string }[];
  remove: { userId: string; upn: string; name: string }[];
  /** 메일 그룹(배포 목록 등): 앱이 바꾸지 않고 Exchange 명령 파일로 */
  exchange?: boolean;
  groupMail?: string;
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
  /** 라이선스 바꾸기(재학생) */
  licenses: ISaLicOp[];
  /** 앱이 새 계정을 만들다 끊기거나 실패해 라이선스가 하나도 없는 학생(고른 라이선스가 있으면 licenses에도 들어감) */
  licLate?: { id: string; name: string }[];
  /** 계정 정보 바꾸기(이미 있는 계정) */
  profiles?: ISaProfileOp[];
  /** 관리자(매니저) 바꾸기 */
  managers?: ISaManagerOp[];
  /** '라이선스'·'반 그룹'·'추가 그룹'·계정 정보 칸을 알아보지 못한 학생(그 학생은 그 일만 하지 않음) */
  columnIssues: { id: string; name: string; text: string; kind: 'group' | 'license' | 'extra' | 'profile' }[];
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
  /** 일부 학생만 올린 명단(그룹을 골라 받은 양식 등): 명단에 없는 학생을 반 그룹에서 빼지 않고 졸업·전출 목록도 만들지 않음 */
  partial?: boolean;
  /** 하지 않을 엑셀 줄(전출·자퇴·휴학 등으로 적힌 줄) */
  excludeRows?: number[];
  /** 이름으로만 찾은 2·3학년도 바꾸기(기본: 바꾸지 않고 '못 찾음'에 후보로 남김) */
  acceptByName?: boolean;
  /** '반 그룹' 칸 값을 찾을 그룹들(읽은 반 그룹 전부) */
  allGroups?: ISaGroup[];
  /** '추가 그룹' 칸 값을 찾을 그룹들(학교 전체 그룹, 없으면 allGroups) */
  extraGroups?: ISaGroup[];
  /** '라이선스' 칸 이름을 찾을 구독 목록 */
  skus?: Pick<ISaSku, 'skuId' | 'skuPartNumber'>[];
  /** 화면에서 고른 새 계정 라이선스(구독 id). unlicensed 학생에게도 넣는다 */
  newSku?: string;
  /** 앱이 만들었지만 라이선스를 넣지 못했을 수 있는 계정 주소(소문자, 기록에서 읽음: studentAccountsApply.unlicensedUpns) */
  unlicensed?: string[];
  /** '관리자(매니저)' 칸 메일을 찾을 학교 계정 전체(없으면 관리자 칸은 바꾸지 않음) */
  people?: ISaPerson[];
  /**
   * 학생을 넣을 수 없는 팀(그룹) id(noStudentTeamIds(settings), 12회차 g1). 이 그룹에는 '추가 그룹'·'반 그룹' 칸이나 반 그룹으로 골라도 넣지 않는다.
   * 주지 않아도 학교 전체 팀(ALWAYS_BLOCKED_TEAMS)은 늘 막는다
   */
  noStudentTeams?: readonly string[];
}

/** 학생 계정 모양: 학번(3~5자리) 또는 '학년도2자리_학번'으로 시작하는 주소(숫자로 시작하는 교직원 계정은 아님). 판정은 noStudentGroups.ts 하나(R13C-5) */
export { isStudentUpn };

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
  /**
   * 학생의 다른 이름(9회차 R9F-5): 올린 줄 비고의 '정식 이름:', 없으면 지금 '학생' 시트 같은 학번 학생이 이름(또는 정식 이름)까지 같을 때
   * 그 학생의 다른 이름(학생 시트 이름이나 정식 이름). 계정 표시 이름이 이 이름이어도 같은 학생으로 본다
   */
  const aliasOf: { [id: string]: string } = {};
  list.forEach((s) => {
    const own = formalNameFromNote((s.raw || {})['비고']);
    const c = curById[s.id];
    const other = c && c.formalName && sameStudentName(c, s.name) ? (studentNameKey(c.name) === studentNameKey(s.name) ? c.formalName : c.name) : '';
    if (own || other) aliasOf[s.id] = own || other;
  });
  const namesOf = (name: string, id?: string): string[] => [name].concat(id && aliasOf[id] ? [aliasOf[id]] : []);
  /** 표시 이름(숫자 뺀 것)에 한글 이름이 있으면 그 이름(또는 다른 이름)과 맞는지. 한글이 없으면(학번만) 비교하지 않음 */
  const nameOk = (d: IDirStudent, name: string, id?: string): boolean => {
    const dn = dispName(d.displayName);
    // 한글 이름이 없으면(학번만) 비교할 수 없어 통과. 있으면 정확히 같아야 함('김민'≠'김카상')
    return !/[가-힣]/.test(dn) || namesOf(name, id).some((n) => !!nameKey(n) && dn === nameKey(n));
  };
  const sameName = (d: IDirStudent, name: string, id?: string): boolean => namesOf(name, id).some((n) => !!nameKey(n) && dispName(d.displayName) === nameKey(n));

  const mk = (s: INyStudent): ISaStudent => ({
    grade: s.grade,
    cls: s.cls,
    num: s.num,
    id: s.id,
    name: s.name,
    row: s.row,
    action: 'unmatched',
    toUpn: newMailOf(s, domain) || targetUpn(year, s.id, domain),
    customUpn: !!newMailOf(s, domain) || undefined,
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
    // 고른 대로 이미 만들어졌으면(바꾼 뒤 다시 그린 미리 보기) 그 계정(R3C-1)
    const made = man === 'new' ? byUpn[base.toUpn] : undefined;
    if (made && sameName(made, s.name, s.id)) return found(base, made, '새로 만든 계정');
    if (man === 'new') return { ...base, action: 'create', how: '새로 만들기로 고름' };
    if (man && byIdKey[man]) return found(base, byIdKey[man], '직접 고름');
    if (excluded[s.row]) return { ...base, action: 'unmatched', why: '명단에 전출·자퇴·휴학 등으로 적혀 있어 하지 않습니다(계속하려면 직접 고르세요).' };
    const already = byUpn[base.toUpn];
    const alreadyOk = (): ISaStudent | undefined => (already ? (nameOk(already, s.name, s.id) ? found(base, already, '이미 새 주소') : mismatch(base, already, '새 주소')) : undefined);
    // '지난 계정' 열
    const pm = prevMailOf(s);
    if (pm) {
      const d = dirOfMail(pm);
      if (d) return nameOk(d, s.name, s.id) ? found(base, d, "'지난 계정' 열") : mismatch(base, d, "'지난 계정' 열");
      return alreadyOk() || { ...base, why: `'지난 계정' ${pm}을 학교 계정에서 찾지 못했습니다.` };
    }
    // '계정' 열이 지금 있는 다른 계정이면 그 계정(새 학년도 명단에 지금 계정을 적어 오는 경우)
    const em = lower(s.email);
    if (em && em !== base.toUpn && dirOfMail(em)) {
      const d = dirOfMail(em) as IDirStudent;
      return nameOk(d, s.name, s.id) ? found(base, d, "'계정' 열") : mismatch(base, d, "'계정' 열");
    }
    // '지난 학번' 열: 주소 규칙(지난 학년도 접두어)으로 바로, 없으면 앱 명단
    const pid = prevIdOf(s);
    if (pid) {
      const byRule = byUpn[targetUpn(year - 1, pid, domain)];
      if (byRule) return nameOk(byRule, s.name, s.id) ? found(base, byRule, "'지난 학번' 열") : mismatch(base, byRule, "'지난 학번' 열");
      const c = curById[pid];
      if (c && !input.rosterIsNew && nameKey(c.name) !== nameKey(s.name) && !sameStudentNames(c, { name: s.name, formalName: aliasOf[s.id] })) return { ...base, action: 'conflict', why: `'지난 학번' ${pid}는 지금 명단에서 ${c.name} 학생입니다(이름이 다름).` };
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
      dir.filter((d) => free(d) && lower(d.userPrincipalName).indexOf(prevPrefix) === 0 && (idOfUpn(d.userPrincipalName) || '')[0] === String(grade) && sameName(d, s.name, s.id));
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
    const other = dir.filter((d) => free(d) && sameName(d, s.name, s.id)).slice(0, 10);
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
  // '새 계정' 칸 값이 주소 모양이 아니면 막음
  students.forEach((s) => {
    const bad = s.customUpn && (s.action === 'rename' || s.action === 'create') ? newMailProblem(s.toUpn, domain) : '';
    if (bad) {
      s.action = 'conflict';
      s.why = bad;
    } else if (s.action === 'keep' && idOfUpn(s.toUpn) && idOfUpn(s.toUpn) !== s.id && !s.why) {
      s.why = `주소를 그대로 둡니다(주소 속 학번 ${idOfUpn(s.toUpn)}, 새 학번 ${s.id}). 새 학번 주소로 바꾸려면 '새 계정' 칸을 고치거나 비워 주세요.`;
    } else if (s.customUpn && (s.action === 'rename' || s.action === 'create') && idOfUpn(s.toUpn) !== s.id) {
      s.why = `'새 계정' ${s.toUpn}의 학번이 학년·반·번호로 만든 학번(${s.id})과 다릅니다. 맞는지 확인해 주세요.`;
    }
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
    if (s.candidates.indexOf(d) < 0 && nameOk(d, s.name, s.id)) s.candidates.push(d);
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
    if (input.partial) return; // 일부 학생 명단: 명단에 없는 학생은 모름
    const d = c.email ? dirOfMail(c.email) : undefined;
    if (d && !taken[d.id] && grades.indexOf(c.grade + 1) < 0 && c.grade < 3) return; // 다음 학년 명단을 안 올린 학년은 모름
    if (d && !taken[d.id]) {
      taken[d.id] = true;
      leaving.push({ userId: d.id, upn: d.userPrincipalName, displayName: d.displayName });
    }
  });
  // ---- 칸('반 그룹'·'라이선스')
  const columnIssues: ISaPlan['columnIssues'] = [];
  const allGroups = input.allGroups || [];
  const skus = input.skus || [];
  const active = (s: ISaStudent): boolean => s.action === 'keep' || s.action === 'rename' || s.action === 'create';
  /** '반 그룹' 칸을 못 알아본 학생: 그 학생의 그룹은 건드리지 않음 */
  const groupHold: { [id: string]: boolean } = {};
  const overrideOf: { [id: string]: ISaGroup } = {};
  /** '반 그룹' 칸을 못 알아본 학생(새 계정 포함, 학번 기준): '추가 그룹'에도 넣지 않음 */
  const holdStudent: { [id: string]: boolean } = {};
  const extraWarned: { [id: string]: boolean } = {};
  /** '추가 그룹' 칸: 넣기만 하는 그룹(빼지 않음) */
  const extraOf: { [id: string]: ISaGroup[] } = {};
  students.forEach((st, i) => {
    const src = list[i];
    const prof = profileColOf(src);
    const curDir = st.userId ? byIdKey[st.userId] : undefined;
    const curProf = curDir ? profileOfDir(curDir) : undefined;
    if (Object.keys(prof).length && active(st) && st.synced && st.action !== 'create') {
      // 받은 양식은 지금 값이 채워져 있으니, 지금 값과 다른 칸이 있을 때만 알림
      if (!curProf || (Object.keys(prof) as SaProfileField[]).some((f) => prof[f] !== curProf[f])) columnIssues.push({ id: st.id, name: st.name, text: '학교 서버(온프레미스)에서 동기화되는 계정이라 계정 정보 칸(성·이름·표시 이름·직함·부서·사무실·사무실 전화)은 여기서 바꾸지 않습니다.', kind: 'profile' });
    } else if (Object.keys(prof).length && active(st)) {
      (Object.keys(prof) as SaProfileField[]).forEach((f) => {
        const v = String(prof[f]);
        if (/^=/.test(v)) {
          columnIssues.push({ id: st.id, name: st.name, text: `'${SA_PROFILE_LABEL[f]}' 칸이 수식(=…) 글자라 바꾸지 않습니다. 엑셀에서 값으로 붙여넣기 해 주세요.`, kind: 'profile' });
          delete prof[f];
        } else if (v.length > SA_PROFILE_MAX[f]) {
          columnIssues.push({ id: st.id, name: st.name, text: `'${SA_PROFILE_LABEL[f]}' 칸이 너무 깁니다(${SA_PROFILE_MAX[f]}자까지). 이 칸은 바꾸지 않습니다.`, kind: 'profile' });
          delete prof[f];
        } else if (isProfileClear(v)) {
          // '-'는 지우기(표시 이름은 지울 수 없어 무시)
          if (f === 'displayName') delete prof[f];
          else prof[f] = '';
        }
      });
      // 주소 바꾸는 학생: 표시 이름 칸이 옛 표시 이름 그대로면(현황 목록 복사) 새 학번 표시 이름으로
      if (st.action === 'rename' && prof.displayName !== undefined && prof.displayName === String(st.fromDisplay || '').replace(/\s+/g, ' ').trim()) delete prof.displayName;
      // 이미 바꾼 학생(한 명 먼저·일부 실패 뒤 다시): 받은 양식의 옛 학번·옛 반이 든 표시 이름·성·부서로 되돌리지 않는다
      if (curProf) {
        const prevId = idOfUpn(prevMailOf(src)) || prevIdOf(src) || undefined;
        (['displayName', 'surname', 'department'] as SaProfileField[]).forEach((f) => {
          if (prof[f] && prof[f] !== curProf[f] && isOldClassText(String(prof[f]), curProf[f], idOfUpn(st.fromUpn || ''), prevId, src)) delete prof[f];
        });
      }
      // 명단 이름이 한글이면 표시 이름에도 그 이름이 그대로 있어야 함(학번만·영문만 적은 값도 막음)
      if (prof.displayName && (/[가-힣]/.test(st.name) || /[가-힣]/.test(dispName(prof.displayName))) && dispName(prof.displayName) !== nameKey(st.name)) {
        columnIssues.push({
          id: st.id,
          name: st.name,
          text: `'표시 이름' 칸(${prof.displayName})에 명단 이름(${st.name})이 그대로 들어 있지 않아 바꾸지 않습니다. 앱이 표시 이름으로 학생 계정을 찾기 때문입니다(학번·괄호 안 글자는 붙여도 됩니다).`,
          kind: 'profile'
        });
        delete prof.displayName;
      }
      // 주소 바꾸는 학생: '부서' 칸이 옛 반(지금 계정 값)과 같으면 현황 목록을 그대로 올린 것 → 새 반으로
      if (st.action === 'rename' && prof.department !== undefined && prof.department === String(st.fromDepartment || '').trim()) delete prof.department;
      if (Object.keys(prof).length) {
        st.profile = prof;
        if (prof.displayName) st.toDisplay = prof.displayName;
      }
    }
    // 반이 바뀐 학생: 지금 값 그대로인 표시 이름·성의 'N학년 N반 N번'·학번, 반 모양 부서를 새 값으로(주소를 그대로 두는 학생도)
    if (curDir && curProf && (st.action === 'keep' || st.action === 'rename') && !st.synced) {
      const p: SaProfile = { ...(st.profile || {}) };
      const same = (f: SaProfileField): boolean => p[f] === undefined || p[f] === curProf[f];
      if (st.action === 'rename') {
        if (p.displayName === undefined) st.toDisplay = reclassText(st.toDisplay, st.grade, st.cls, st.num);
      } else if (same('displayName')) {
        // 주소(속 학번)를 그대로 두므로 표시 이름의 학번도 그대로 두고 'N학년 N반 N번'만 고침
        const v = reclassText(curDir.displayName, st.grade, st.cls, st.num).replace(/\s+/g, ' ').trim();
        if (v && v !== curProf.displayName) {
          p.displayName = v;
          st.toDisplay = v;
        }
      }
      if (same('surname') && curProf.surname) {
        const v = reclassText(curProf.surname, st.grade, st.cls, st.num);
        if (v !== curProf.surname) p.surname = v;
      }
      if (st.action === 'keep' && same('department') && curProf.department) {
        const v = /^\d\s*학년\s*\d{1,2}\s*반$/.test(curProf.department) ? `${st.grade}학년 ${st.cls}반` : reclassText(curProf.department, st.grade, st.cls, st.num);
        if (v.replace(/\s/g, '') !== curProf.department.replace(/\s/g, '')) p.department = v;
      }
      if (Object.keys(p).length) st.profile = p;
    }
    // '[N학년 N반 N번]이름' 형식 학교의 새 계정: 비운 성은 '[N학년 N반]', 비운 이름(성 빼고)은 학생 이름
    if (st.action === 'create' && input.nameFormat === 'className' && /^\d{5}$/.test(st.id)) {
      const p: SaProfile = { ...(st.profile || {}) };
      if (p.surname === undefined) p.surname = classSurnameOf(st.id);
      if (p.givenName === undefined) p.givenName = st.name;
      st.profile = p;
    }
    // '관리자(매니저)' 칸(1.96.0): 메일로 계정을 찾는다. '-'는 지우기
    const mraw = rawOf(src, MANAGER_COL).replace(/\s+/g, '');
    if (mraw && active(st)) {
      const clear = isProfileClear(mraw);
      // 엑셀 하이퍼링크 복사(mailto:, 이름 <메일>)도 메일만
      const mm = clear ? '' : (/<([^>]+)>/.exec(mraw) || [])[1] ? lower((/<([^>]+)>/.exec(mraw) || [])[1]).replace(/^mailto:/, '') : lower(mraw).replace(/^mailto:/, '');
      const curMgr = curDir ? curDir.manager : undefined;
      // 지금 값 양식을 그대로 올린 학생(지금 관리자와 같음)은 검사 없이 넘어간다
      const same = !!curDir && curMgr !== undefined && personMail(curMgr) === mm && st.action !== 'create';
      const found = mm ? (input.people || []).filter((u) => lower(u.mail || '') === mm || lower(u.userPrincipalName || '') === mm) : [];
      const problem = same
        ? ''
        : st.synced && st.action !== 'create'
          ? '학교 서버(온프레미스)에서 동기화되는 계정이라 관리자(매니저)는 여기서 바꾸지 않습니다.'
          : !clear && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(mm)
            ? `'관리자(매니저)' 칸(${mraw})은 메일 주소 모양이 아니라 바꾸지 않습니다. 담임 등 선생님의 학교 메일을 적어 주세요.`
            : !clear && !input.people
              ? '학교 계정 목록을 읽지 못해 관리자(매니저)는 바꾸지 않습니다. 잠시 뒤 \'다시 읽기\'를 누르고 다시 올려 주세요.'
              : mm && !found.length
                ? `관리자(매니저) ${mm} 계정을 찾지 못해 바꾸지 않습니다. 학교 메일이 맞는지 확인해 주세요.`
                : found.length > 1
                  ? `관리자(매니저) ${mm}을(를) 쓰는 계정이 여럿이라 누구인지 정할 수 없어 바꾸지 않습니다.`
                  : found.length && st.userId && found[0].id === st.userId
                    ? '자기 자신을 관리자(매니저)로 정할 수 없습니다.'
                    : found.length && isStudentUpn(String(found[0].userPrincipalName || ''))
                      ? `관리자(매니저) ${mm}은(는) 학생 계정입니다. 선생님 메일을 적어 주세요.`
                      : found.length && found[0].accountEnabled === false
                        ? `관리자(매니저) ${mm}은(는) 로그인이 막힌(사용 중지) 계정이라 바꾸지 않습니다.`
                        : '';
      if (problem) columnIssues.push({ id: st.id, name: st.name, text: problem, kind: 'profile' });
      else if (!same) {
        // 지금 값과 같은 모양(메일, 없으면 로그인 주소)으로
        st.manager = found.length ? personMail(found[0]) : mm;
        if (found.length) {
          st.managerId = found[0].id;
          st.managerName = String(found[0].displayName || '');
        }
      }
    }
    const extra = extraColOf(src);
    if (extra.length && active(st)) {
      extra.forEach((t) => {
        const g = findGroupByText(input.extraGroups || allGroups, t);
        // 학생을 넣을 수 없는 팀(학교 전체 팀 등)은 그룹 문제처럼 넣지 않는다(12회차 g1). 다른 메일·보안 그룹은 그대로
        const problem = g ? studentGroupBlock(g, input.noStudentTeams) || groupProblem(g) : undefined;
        const bad = !g
          ? `'추가 그룹' 칸의 '${t}' 그룹을 찾지 못해 이 그룹에는 넣지 않습니다(그룹 메일 주소나 정확한 이름으로 적어 주세요).`
          : problem
            ? `'추가 그룹' 칸: ${problem}`
            : '';
        if (bad || !g) columnIssues.push({ id: st.id, name: st.name, text: bad, kind: 'extra' });
        else if (!(extraOf[st.id] || []).some((x) => x.id === g.id)) {
          (extraOf[st.id] = extraOf[st.id] || []).push(g);
          if (g.securityEnabled && !classOfGroup(g) && !extraWarned[g.id]) {
            extraWarned[g.id] = true;
            columnIssues.push({ id: st.id, name: st.name, text: `'추가 그룹' 칸의 '${g.displayName}'은 보안 그룹이라, 넣으면 그 그룹에 걸린 파일·팀·라이선스 권한도 받습니다. 학생이 들어가도 되는 그룹인지 확인해 주세요(넣기는 합니다).`, kind: 'extra' });
          }
        }
      });
      if (extraOf[st.id]) st.extraGroups = extraOf[st.id].map((g) => g.mail || g.displayName);
    }
    const gtext = groupColOf(src);
    if (gtext && active(st)) {
      const g = findGroupByText(allGroups, gtext);
      // 학생을 넣을 수 없는 팀(학교 전체 팀 등)은 그룹 문제처럼 막는다(12회차 g1)
      const problem = g ? studentGroupBlock(g, input.noStudentTeams) || groupProblem(g) : undefined;
      const bad = !g
        ? `'반 그룹' 칸의 '${gtext}' 그룹을 찾지 못해 이 학생의 그룹은 바꾸지 않습니다(반 그룹 모양의 그룹 메일 주소·이름으로 적어 주세요).`
        : problem
          ? `'반 그룹' 칸: ${problem} 이 학생의 그룹은 바꾸지 않습니다.`
          : Object.keys(input.groupOf).filter((k) => input.groupOf[k] && (input.groupOf[k] as ISaGroup).id === g.id).length > 1
            ? `'반 그룹' 칸의 '${g.displayName}'을 여러 반에 골라 두어 이 학생의 그룹은 바꾸지 않습니다.`
            : '';
      if (bad || !g) {
        columnIssues.push({ id: st.id, name: st.name, text: st.action === 'create' ? `${bad} 새 계정은 반 그룹 없이 만들어지니 칸을 고쳐 다시 미리 보기를 만들어 주세요.` : bad, kind: 'group' });
        if (st.userId) groupHold[st.userId] = true;
        holdStudent[st.id] = true;
      } else {
        overrideOf[st.id] = g;
        st.groupOverride = g.mail || g.displayName;
      }
    }
    const ltext = licColOf(src);
    if (ltext && active(st)) {
      // 새 계정은 칸을 못 알아보면 화면 기본 라이선스도 넣지 않는다(적은 것과 다른 라이선스가 들어가지 않게)
      const fresh = st.action === 'create';
      const tail = fresh ? '이 새 계정은 라이선스 없이 만듭니다(관리 센터나 다음 실행에서 넣어 주세요).' : '이 학생의 라이선스는 바꾸지 않습니다.';
      if (!skus.length) {
        columnIssues.push({ id: st.id, name: st.name, text: `라이선스 목록을 읽지 못해 '라이선스' 칸은 적용하지 않습니다. ${tail}`, kind: 'license' });
        if (fresh) st.licWant = [];
      } else {
        const r = parseLicenses(ltext, skus);
        if (r.unknown.length) {
          columnIssues.push({ id: st.id, name: st.name, text: `'라이선스' 칸의 ${r.unknown.map((x) => `'${x}'`).join(', ')}을(를) 학교 구독에서 찾지 못했습니다. ${tail}`, kind: 'license' });
          if (fresh) st.licWant = [];
        } else st.licWant = r.ids;
      }
    }
  });

  // ---- 새 계정을 만들다 끊기거나 라이선스만 실패한 학생: 다시 하면 '그대로'가 되어 라이선스 없이 남으므로 이어서 넣는다
  const licLate: { id: string; name: string }[] = [];
  students.forEach((st, i) => {
    if (st.action !== 'keep' || st.licWant || (input.unlicensed || []).indexOf(st.toUpn) < 0 || licColOf(list[i])) return;
    const d = byIdKey[st.userId as string];
    if (!d || !d.assignedLicenses || d.assignedLicenses.length) return;
    licLate.push({ id: st.id, name: st.name });
    if (input.newSku) st.licWant = [input.newSku];
  });

  // ---- 라이선스(재학생): 적은 것만 남기고 나머지는 회수
  const licenses: ISaLicOp[] = [];
  students.forEach((st) => {
    if (!st.licWant || !st.userId || (st.action !== 'keep' && st.action !== 'rename')) return;
    const d = byIdKey[st.userId];
    const cur = ((d && d.assignedLicenses) || []).map((l) => lower(l.skuId));
    const want = st.licWant.map(lower);
    const add = st.licWant.filter((x) => cur.indexOf(lower(x)) < 0);
    // 그룹으로 받은 라이선스는 개인에게서 뺄 수 없다(그 그룹에서 빼야 함): 직접 받은 것만 뺀다
    const direct = (x: string): boolean => !d || !licViaGroupOnly(d, x);
    const unwanted = ((d && d.assignedLicenses) || []).map((l) => l.skuId).filter((x) => want.indexOf(lower(x)) < 0);
    const remove = unwanted.filter(direct);
    const stuck = unwanted.filter((x) => !direct(x));
    // 양식의 라이선스 칸은 직접 받은 것만 채우므로(그룹으로 받은 것은 참고 칸), 채운 값 그대로면 알리지 않고 '없음'이거나 칸을 고쳐 바뀌는 것이 있을 때만 알린다
    if (stuck.length && (!want.length || add.length || remove.length))
      columnIssues.push({
        id: st.id,
        name: st.name,
        kind: 'license',
        text: `그룹으로 받은 라이선스(${stuck.map((x) => { const k = skus.find((u) => lower(u.skuId) === lower(x)); return k ? skuName(k) : x.slice(0, 8); }).join(', ')})는 학생 계정에서 뺄 수 없어 그대로 둡니다(라이선스를 주는 그룹에서 빼야 함).`
      });
    if (add.length || remove.length) licenses.push({ id: st.id, name: st.name, userId: st.userId, upn: st.toUpn, add, remove, noLocation: (add.length > 0 && !(d && d.usageLocation)) || undefined });
  });

  // ---- 반 그룹
  const groups: ISaGroupOp[] = [];
  const groupIssues: ISaPlan['groupIssues'] = [];
  const classes = Array.from(new Set(list.map((s) => classKey(s.grade, s.cls))));
  // 새 명단에 있는 학년의 그룹은 반이 사라졌어도(10반 → 9반) 비워야 하므로 groupOf의 모든 반을 본다
  Object.keys(input.groupOf).forEach((k) => {
    if (classes.indexOf(k) < 0 && grades.indexOf(Number(k.split('-')[0])) >= 0) classes.push(k);
  });
  // 일부 학생 명단: 명단 학생이 지금 들어 있는 반 그룹도 살핌(다른 학년 반으로 옮긴 학생을 옛 반 그룹에서 빼게, 빼기는 명단 학생만)
  if (input.partial) {
    const mine: { [id: string]: boolean } = {};
    students.forEach((s) => {
      if (s.userId && (s.action === 'keep' || s.action === 'rename')) mine[s.userId] = true;
    });
    Object.keys(input.groupOf).forEach((k) => {
      const g = input.groupOf[k];
      if (g && classes.indexOf(k) < 0 && (input.members[g.id] || []).some((m) => mine[m.id])) classes.push(k);
    });
  }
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
  // 애매한 학생(못 찾음·겹침)·'반 그룹' 칸을 못 알아본 학생의 지금 계정은 빼지 않는다(나중에 고르면 다시)
  const hold: { [id: string]: boolean } = { ...groupHold };
  students.forEach((s) => {
    if (s.action !== 'conflict' && s.action !== 'unmatched') return;
    if (s.userId) hold[s.userId] = true;
    (s.candidates || []).forEach((d) => (hold[d.id] = true));
  });
  /** 학생이 들어갈 그룹: '반 그룹' 칸 → 그 반 그룹. 칸을 못 알아본 학생은 그룹 작업 없음 */
  const groupFor = (s: ISaStudent): ISaGroup | undefined => {
    if (s.userId && groupHold[s.userId]) return undefined;
    if (!s.userId && columnIssues.some((x) => x.id === s.id && x.kind === 'group')) return undefined;
    return overrideOf[s.id] || input.groupOf[classKey(s.grade, s.cls)];
  };
  // 살펴볼 그룹: 반마다 고른 그룹 + '반 그룹' 칸에 적힌 그룹
  const todo: { g: number; c: number; grp: ISaGroup; addOnly?: boolean }[] = [];
  const done: { [gid: string]: boolean } = {};
  classes
    .map((k) => k.split('-').map(Number))
    .sort((a, b) => a[0] - b[0] || a[1] - b[1])
    .forEach(([g, c]) => {
      const grp = input.groupOf[classKey(g, c)];
      if (!grp) {
        if (list.some((s) => s.grade === g && s.cls === c)) groupIssues.push({ grade: g, cls: c, text: `${g}학년 ${c}반 그룹을 찾지 못했습니다(그룹 작업 없음).` });
        return;
      }
      if (dupGroups[grp.id]) {
        groupIssues.push({ grade: g, cls: c, text: `'${grp.displayName}' 그룹을 여러 반에 골랐습니다. 반마다 다른 그룹을 골라 주세요(이 그룹은 바꾸지 않음).` });
        done[grp.id] = true;
        return;
      }
      if (!done[grp.id]) todo.push({ g, c, grp });
      done[grp.id] = true;
    });
  // '반 그룹'·'추가 그룹' 칸에만 나온 그룹(어느 반 그룹으로도 고르지 않음)은 넣기만 한다(다른 회원은 건드리지 않음)
  const onlyAdd = (grp: ISaGroup): void => {
    if (done[grp.id]) return;
    done[grp.id] = true;
    const k = classOfGroup(grp);
    todo.push({ g: k ? k.grade : 0, c: k ? k.cls : 0, grp, addOnly: true });
  };
  Object.keys(overrideOf).forEach((sid) => onlyAdd(overrideOf[sid]));
  Object.keys(extraOf).forEach((sid) => {
    if (holdStudent[sid]) return;
    extraOf[sid].forEach(onlyAdd);
  });
  /** 이 학생이 이 그룹에 있어야 하나: 반 그룹(또는 '반 그룹' 칸) + '추가 그룹' 칸 */
  const wants = (s: ISaStudent, grp: ISaGroup): boolean =>
    groupFor(s) === grp || (!holdStudent[s.id] && !(s.userId && groupHold[s.userId]) && (extraOf[s.id] || []).some((x) => x.id === grp.id));
  todo.forEach(({ g, c, grp, addOnly }) => {
    // 학생을 넣을 수 없는 팀을 반 그룹으로 고른 경우: 이 그룹은 넣지도 빼지도 않는다(12회차 g1)
    const problem = studentGroupBlock(grp, input.noStudentTeams) || groupProblem(grp);
    if (problem) {
      groupIssues.push({ grade: g, cls: c, text: problem });
      return;
    }
    const want = students.filter((s) => active(s) && wants(s, grp));
    const now = (input.members[grp.id] || []).filter((m) => isStudentUpn(m.userPrincipalName));
    const nowIds: { [id: string]: boolean } = {};
    now.forEach((m) => (nowIds[m.id] = true));
    const wantIds: { [id: string]: boolean } = {};
    want.forEach((s) => {
      if (s.userId) wantIds[s.userId] = true;
    });
    const add = want.filter((s) => !s.userId || !nowIds[s.userId]).map((s) => ({ userId: s.userId, upn: s.toUpn, name: s.name }));
    // 빼는 회원: 이번에 찾은 학생(다른 그룹으로 감), 졸업·전출 목록 학생, 또는 못 찾은 학생이 하나도 없을 때만.
    // 못 찾은 학생이 남아 있으면 누구 계정인지 모르는 회원은 그대로 둔다(그 학생이 반 그룹에서 빠지지 않게)
    const removable = (id: string): boolean => !!matchedIds[id] || (!input.partial && (!!leftIds[id] || !unresolved));
    const remove = (addOnly ? [] : now).filter((m) => !wantIds[m.id] && !hold[m.id] && removable(m.id)).map((m) => ({ userId: m.id, upn: m.userPrincipalName, name: m.displayName || m.userPrincipalName }));
    const ex = groupViaExchange(grp);
    if (add.length || remove.length) groups.push({ grade: g, cls: c, groupId: grp.id, groupName: grp.displayName, add, remove, exchange: ex || undefined, groupMail: grp.mail });
  });

  // 계정 정보 칸: 이미 있는 계정은 지금 값과 다른 칸만(주소 바꾸는 학생의 표시 이름·부서는 주소 바꾸기에서 함께)
  const dirById: { [id: string]: IDirStudent } = {};
  input.dir.forEach((d) => (dirById[d.id] = d));
  const profiles: ISaProfileOp[] = [];
  students
    .filter((s) => !!s.profile && !!s.userId && (s.action === 'keep' || s.action === 'rename'))
    .forEach((s) => {
      const d = dirById[s.userId as string];
      if (!d) return;
      const cur = profileOfDir(d);
      const phones = (d.businessPhones || []).filter((x) => !!x);
      const before: SaProfile = {};
      const after: SaProfile = {};
      (Object.keys(s.profile as SaProfile) as SaProfileField[]).forEach((f) => {
        if (s.action === 'rename' && (f === 'displayName' || f === 'department')) return;
        const v = (s.profile as SaProfile)[f] as string;
        if (f === 'businessPhones' && phones.length > 1 && v !== cur[f]) {
          columnIssues.push({ id: s.id, name: s.name, text: `지금 사무실 전화 번호가 ${phones.length}개라(${phones.join(', ')}) '사무실 전화' 칸은 바꾸지 않습니다. 관리 센터에서 바꿔 주세요.`, kind: 'profile' });
          return;
        }
        if (v !== cur[f]) {
          after[f] = v;
          before[f] = cur[f];
        }
      });
      if (Object.keys(after).length) profiles.push({ id: s.id, name: s.name, userId: s.userId as string, upn: s.toUpn, before, after });
    });

  // 관리자(매니저): 이미 있는 계정은 지금 관리자와 다를 때만, 새 계정은 적은 관리자가 있을 때만(만든 뒤 정함)
  const managers: ISaManagerOp[] = [];
  students
    .filter((s) => s.manager !== undefined && (s.action === 'keep' || s.action === 'rename' || s.action === 'create'))
    .forEach((s) => {
      const after = s.manager as string;
      if (s.action === 'create') {
        if (after) managers.push({ id: s.id, name: s.name, upn: s.toUpn, before: '', after, afterId: s.managerId, afterName: s.managerName });
        return;
      }
      const d = s.userId ? dirById[s.userId] : undefined;
      if (!d) return;
      if (d.manager === undefined) {
        columnIssues.push({ id: s.id, name: s.name, text: '지금 관리자(매니저)를 읽지 못해 관리자(매니저) 칸은 바꾸지 않습니다. 잠시 뒤 \'다시 읽기\'를 누르고 다시 올려 주세요.', kind: 'profile' });
        return;
      }
      const before = personMail(d.manager);
      if (before === after || (!!d.manager && !!s.managerId && d.manager.id === s.managerId)) return;
      managers.push({ id: s.id, name: s.name, userId: d.id, upn: s.toUpn, before, beforeId: d.manager ? d.manager.id : undefined, after, afterId: s.managerId, afterName: s.managerName });
    });

  return { year, domain, students, groups, groupIssues, leaving, grades, licenses, licLate, profiles, managers, columnIssues };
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
  if (!s) return { ...plan, students: [], groups: [], leaving: [], licenses: [], profiles: [], managers: [] };
  const mine = (u: { userId?: string; upn: string }): boolean => (s.userId ? u.userId === s.userId : false) || lower(u.upn) === s.toUpn || (!!s.fromUpn && lower(u.upn) === lower(s.fromUpn));
  const groups = plan.groups
    .map((g) => ({ ...g, add: g.add.filter(mine), remove: g.remove.filter(mine) }))
    .filter((g) => g.add.length || g.remove.length);
  return { ...plan, students: [s], groups, leaving: [], licenses: (plan.licenses || []).filter((l) => l.id === s.id), profiles: (plan.profiles || []).filter((l) => l.id === s.id), managers: (plan.managers || []).filter((l) => l.id === s.id) };
}

export interface ISaCounts {
  create: number;
  rename: number;
  keep: number;
  unmatched: number;
  conflict: number;
  /** 앱이 바로 바꾸는 그룹 넣기·빼기 */
  groupAdd: number;
  groupRemove: number;
  /** 메일 그룹(명령 파일로) 넣기·빼기 */
  exAdd: number;
  exRemove: number;
  /** 라이선스 바꿀 재학생 */
  license: number;
  /** 계정 정보(성·이름·직함 등) 바꿀 재학생 */
  profile: number;
  /** 관리자(매니저) 바꿀 학생(새 계정 포함) */
  manager: number;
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
    groupAdd: p.groups.filter((g) => !g.exchange).reduce((t, g) => t + g.add.length, 0),
    groupRemove: p.groups.filter((g) => !g.exchange).reduce((t, g) => t + g.remove.length, 0),
    exAdd: p.groups.filter((g) => g.exchange).reduce((t, g) => t + g.add.length, 0),
    exRemove: p.groups.filter((g) => g.exchange).reduce((t, g) => t + g.remove.length, 0),
    license: (p.licenses || []).length,
    profile: (p.profiles || []).length,
    manager: (p.managers || []).length,
    byName: p.students.filter((s) => s.byName && s.action === 'rename').length,
    transfer: p.students.filter((s) => s.transfer && s.action === 'create').length,
    byNameHeld: p.students.filter((s) => s.byName && s.action === 'unmatched').length
  };
}

/** 미리 보기 알림: 앱이 만들었지만 라이선스가 없는 학생(picked: 새 계정 라이선스를 골랐는지) */
export function licLateText(list: { id: string; name: string }[], picked: boolean): string {
  const who = `새 계정을 만들 때 라이선스를 넣지 못한 학생 ${list.length}명(${allNames(list.map((x) => `${x.id} ${x.name}`), '명', 10)})`;
  return picked ? `${who}에게 고른 라이선스를 이번에 함께 넣습니다.` : `${who}은 라이선스가 없습니다. 아래 '새 계정 라이선스'를 고르면 이번에 함께 넣습니다.`;
}

/**
 * 라이선스가 모자라는 구독: 이번에 더 쓰는 수(새 계정 + 재학생 넣기 − 재학생 빼기)가 남은 수보다 많은 것.
 * defaultSku = 화면에서 고른 새 계정 라이선스('라이선스' 칸이 없는 새 계정에 넣음)
 */
export function licenseShort(plan: ISaPlan, skus: ISaSku[], defaultSku?: string): { skuId: string; name: string; need: number; free: number }[] {
  const need: { [id: string]: number } = {};
  const bump = (id: string, n: number): void => {
    const k = lower(id);
    need[k] = (need[k] || 0) + n;
  };
  plan.students.filter((s) => s.action === 'create').forEach((s) => (s.licWant ? s.licWant : defaultSku ? [defaultSku] : []).forEach((id) => bump(id, 1)));
  (plan.licenses || []).forEach((l) => {
    l.add.forEach((id) => bump(id, 1));
    l.remove.forEach((id) => bump(id, -1));
  });
  return skus
    .map((k) => ({ skuId: k.skuId, name: skuName(k), need: need[lower(k.skuId)] || 0, free: Math.max(0, k.enabled - k.consumed) }))
    .filter((x) => x.need > 0 && x.need > x.free);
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

/**
 * 그룹으로 라이선스를 주는 학교의 미리 보기 알림.
 * - 라이선스를 주는 그룹에서 빠지는데, 같은 라이선스를 다른 그룹(남는 그룹·새로 들어가는 그룹)이나 직접으로 받지 못하는 학생
 * - 화면 라이선스를 '넣지 않음'으로 만들면서 라이선스를 주는 그룹 어디에도 들어가지 않는 새 계정
 */
/** 그룹 이름 몇 개('가', '나') */
const groupNames = (xs: ISaGroup[]): string => xs.slice(0, 3).map((g) => `'${g.displayName}'`).join(', ');

export function groupLicenseNotes(plan: ISaPlan, dir: IDirStudent[], groups: ISaGroup[], newSku?: string, members?: { [groupId: string]: { id: string }[] }): string[] {
  const lower = (x: string): string => String(x || '').toLowerCase();
  // 학생이 실제로 라이선스를 받고 있는 그룹만(선생님 라이선스 그룹 등은 빼고)
  const studentLicGroup: { [gid: string]: boolean } = {};
  const studentSku: { [sku: string]: boolean } = {};
  dir.forEach((u) =>
    (u.licenseAssignmentStates || []).forEach((t) => {
      if (!t.assignedByGroup) return;
      studentLicGroup[t.assignedByGroup] = true;
      studentSku[lower(t.skuId)] = true;
    })
  );
  // 라이선스를 주는 모든 그룹(새 학년도 반 그룹처럼 아직 학생이 없는 그룹도, 넣기·남기 판단용)
  const licOf: { [gid: string]: string[] } = {};
  groups.forEach((g) => {
    const l = (g.assignedLicenses || []).map((x) => lower(x.skuId));
    if (l.length) licOf[g.id] = l;
  });
  // 안내에 이름을 적는 그룹: 학생이 지금 라이선스를 받고 있는 그룹
  const licGroups = groups.filter((g) => !!licOf[g.id] && studentLicGroup[g.id]);
  if (!licGroups.length) return [];
  const dynamic = (g: ISaGroup): boolean => (g.groupTypes || []).indexOf('DynamicMembership') >= 0 || !!g.membershipRule;
  const byId: { [id: string]: IDirStudent } = {};
  dir.forEach((u) => (byId[u.id] = u));
  const leaving: { [uid: string]: string[] } = {};
  const joining: { [key: string]: string[] } = {};
  (plan.groups || []).forEach((op) => {
    if (op.remove.length && licOf[op.groupId]) op.remove.forEach((r) => (leaving[r.userId] = (leaving[r.userId] || []).concat(op.groupId)));
    if (licOf[op.groupId])
      op.add.forEach((a) => {
        const k = a.userId || lower(a.upn);
        joining[k] = (joining[k] || []).concat(licOf[op.groupId]);
      });
  });
  // 지금 회원이고 빠지지 않는 라이선스 그룹(라이선스 반영이 늦어 받은 방법에 아직 안 보이는 경우)
  const memberOf = (uid: string, gone: string[]): string[] => {
    const out: string[] = [];
    Object.keys(licOf).forEach((gid) => {
      if (gone.indexOf(gid) < 0 && ((members && members[gid]) || []).some((m) => m.id === uid)) out.push(...licOf[gid]);
    });
    return out;
  };
  // 계속 다니는 학생만(졸업·전출로 반 그룹에서 빠지는 학생은 라이선스가 빠져도 됨)
  const staying: { [uid: string]: boolean } = {};
  plan.students.forEach((s) => {
    if (s.userId && (s.action === 'keep' || s.action === 'rename')) staying[s.userId] = true;
  });
  const lose: { name: string; group: string }[] = [];
  Object.keys(leaving).forEach((uid) => {
    const u = byId[uid];
    if (!u || !staying[uid]) return;
    const states = u.licenseAssignmentStates || [];
    const gone = leaving[uid];
    const skusFromGone = states.filter((t) => t.assignedByGroup && gone.indexOf(t.assignedByGroup) >= 0).map((t) => lower(t.skuId));
    const kept = memberOf(uid, gone);
    const still = (sku: string): boolean =>
      states.some((t) => lower(t.skuId) === sku && (!t.assignedByGroup || gone.indexOf(t.assignedByGroup) < 0)) || (joining[uid] || []).indexOf(sku) >= 0 || kept.indexOf(sku) >= 0;
    if (skusFromGone.some((x) => !still(x))) {
      const g = groups.find((x) => x.id === gone[0]);
      lose.push({ name: u.displayName, group: g ? g.displayName : gone[0] });
    }
  });
  const out: string[] = [];
  if (lose.length)
    out.push(
      `라이선스를 주는 그룹에서 빠지면서 같은 라이선스를 다른 그룹으로 받지 못하는 학생 ${lose.length}명은 그 라이선스가 회수됩니다(예: ${lose
        .slice(0, 3)
        .map((x) => `${x.name}(${x.group} 그룹에서 빠짐)`)
        .join(', ')}). 새 반 그룹에도 같은 라이선스를 걸었는지 관리 센터에서 확인해 주세요.`
    );
  if (!newSku) {
    const fresh = plan.students.filter((s) => s.action === 'create' && !(s.licWant && s.licWant.length) && !(joining[lower(s.toUpn)] || []).some((x) => studentSku[x]));
    const dyn = licGroups.filter(dynamic);
    const fixed = licGroups.filter((g) => !dynamic(g));
    if (fresh.length && fixed.length)
      out.push(
        `새 계정 ${fresh.length}명은 학생 라이선스를 주는 그룹(${groupNames(fixed)})에 들어가지 않아 라이선스 없이 만들어집니다. 그 그룹을 양식의 '추가 그룹' 칸에 적거나, 아래 '새 계정 라이선스'를 골라 주세요.${
          dyn.length ? ` (동적 그룹 ${groupNames(dyn)}은 규칙에 맞으면 자동으로 받습니다.)` : ''
        }`
      );
    else if (fresh.length && dyn.length) out.push(`새 계정 ${fresh.length}명은 동적 그룹 ${groupNames(dyn)}의 규칙에 맞으면 그 그룹에서 라이선스를 자동으로 받습니다. 새 주소가 규칙에 맞는지 확인해 주세요.`);
  }
  // 동적 라이선스 그룹의 규칙이 주소·부서 등을 보면 주소·계정 정보 바꾸기로 빠질 수 있음
  const changes = plan.students.some((s) => s.action === 'rename') || (plan.profiles || []).length > 0;
  const risky = licGroups.filter((g) => dynamic(g) && /userPrincipalName|mail|department|jobTitle|displayName|officeLocation/i.test(g.membershipRule || ''));
  if (changes && risky.length)
    out.push(`학생 라이선스를 주는 동적 그룹 ${groupNames(risky)}의 규칙이 주소·부서 등을 봅니다. 주소·계정 정보를 바꾼 뒤에도 규칙에 맞는지 확인해 주세요(규칙: ${String(risky[0].membershipRule).slice(0, 120)}).`);
  return out;
}
