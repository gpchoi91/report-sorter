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
  accountEnabled?: boolean;
  usageLocation?: string;
}

export interface ISaGroup {
  id: string;
  displayName: string;
  mail?: string;
  mailEnabled?: boolean;
  securityEnabled?: boolean;
  groupTypes?: string[];
}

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

/** Graph로 회원을 바꿀 수 있는 그룹인지: Microsoft 365 그룹, 메일 없는 보안 그룹만(배포 목록·메일 사용 보안 그룹은 Exchange에서만) */
export function groupEditable(g: ISaGroup): boolean {
  const unified = (g.groupTypes || []).indexOf('Unified') >= 0;
  if (unified) return true;
  return !!g.securityEnabled && !g.mailEnabled;
}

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
  for (const k of keys) if (raw[k]) return String(raw[k]).trim();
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
  disabled?: boolean;
  /** 같은 이름 등 고를 수 있는 계정(unmatched일 때) */
  candidates?: IDirStudent[];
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
  /** 못 찾은 2·3학년 학생도 새 계정 만들기(전입생) */
  createUnmatched?: boolean;
}

export const isStudentUpn = (upn: string): boolean => /^\d/.test(lower(upn));

export function buildPlan(input: ISaPlanInput): ISaPlan {
  const { year, domain, list, current, dir } = input;
  const manual = input.manual || {};
  const byUpn: { [u: string]: IDirStudent } = {};
  const byIdKey: { [id: string]: IDirStudent } = {};
  dir.forEach((d) => {
    byUpn[lower(d.userPrincipalName)] = d;
    byIdKey[d.id] = d;
  });
  const curById: { [id: string]: IStudent } = {};
  current.forEach((s) => (curById[`${s.grade}${String(s.cls).padStart(2, '0')}${String(s.num).padStart(2, '0')}`] = s));
  /** 계정 주소 → 지금 명단 학생 */
  const curByMail: { [m: string]: IStudent } = {};
  current.forEach((s) => {
    if (s.email) curByMail[lower(s.email)] = s;
  });
  const dirOfMail = (m: string): IDirStudent | undefined => (m ? byUpn[lower(m)] : undefined);

  const students: ISaStudent[] = list.map((s) => {
    const toUpn = targetUpn(year, s.id, domain);
    const base: ISaStudent = {
      grade: s.grade,
      cls: s.cls,
      num: s.num,
      id: s.id,
      name: s.name,
      row: s.row,
      action: 'unmatched',
      toUpn,
      toDisplay: displayNameOf(input.nameFormat, s.id, s.name)
    };
    const found = (d: IDirStudent, how: string): ISaStudent => {
      const same = lower(d.userPrincipalName) === toUpn;
      return {
        ...base,
        action: same ? 'keep' : 'rename',
        how,
        userId: d.id,
        fromUpn: d.userPrincipalName,
        fromDisplay: d.displayName,
        toDisplay: renameDisplay(d.displayName, idOfUpn(d.userPrincipalName), s.id),
        disabled: d.accountEnabled === false
      };
    };
    const man = manual[s.id];
    if (man === 'skip') return { ...base, action: 'unmatched', why: '관리자가 하지 않음으로 정함' };
    if (man === 'new') return { ...base, action: 'create', how: '관리자가 새로 만들기로 정함' };
    if (man && byIdKey[man]) return found(byIdKey[man], '관리자가 직접 고름');
    // 이미 새 주소인 계정(중간에 끊긴 뒤 다시 하는 경우). 지난 계정·학번 열이 다른 계정을 가리키면 그쪽이 먼저
    const already = byUpn[toUpn];
    const alreadyOk = (): ISaStudent | undefined => (already ? found(already, '이미 새 주소') : undefined);
    // 1) '지난 계정' 열
    const pm = prevMailOf(s);
    if (pm) {
      const d = dirOfMail(pm);
      if (d) return found(d, "'지난 계정' 열");
      return alreadyOk() || { ...base, why: `'지난 계정' ${pm} 계정을 학교 계정 목록에서 찾지 못했습니다.` };
    }
    // 2) '계정' 열이 지금 있는 다른 계정이면 그 계정(새 학년도 명단에 지금 계정을 적어 오는 경우)
    const em = lower(s.email);
    if (em && em !== toUpn && dirOfMail(em)) return found(dirOfMail(em) as IDirStudent, "'계정' 열");
    // 3) '지난 학번' 열 → 지금 명단의 그 학생 계정
    const pid = prevIdOf(s);
    if (pid) {
      // 주소 규칙으로 바로: 지난 학년도 계정(예: 26_10101). 앱 명단이 이미 새 학년도로 바뀌었어도 찾을 수 있다
      const byRule = byUpn[targetUpn(year - 1, pid, domain)];
      if (byRule) {
        const dn = nameKey(byRule.displayName);
        if (/[가-힣]/.test(dn) && dn.indexOf(nameKey(s.name)) < 0) return { ...base, action: 'conflict', why: `'지난 학번' ${pid}의 계정 ${byRule.userPrincipalName}은 ${byRule.displayName} 학생입니다(이름이 다름).` };
        return found(byRule, "'지난 학번' 열");
      }
      const c = curById[pid];
      if (c && nameKey(c.name) !== nameKey(s.name)) return { ...base, action: 'conflict', why: `'지난 학번' ${pid}는 지금 명단에서 ${c.name} 학생입니다(이름이 다름).` };
      if (c && c.email && dirOfMail(c.email)) return found(dirOfMail(c.email) as IDirStudent, "'지난 학번' 열");
      return alreadyOk() || { ...base, why: `'지난 학번' ${pid} 학생의 계정을 지금 명단·학교 계정에서 찾지 못했습니다.` };
    }
    // 4) 이미 새 주소
    if (already) return found(already, '이미 새 주소');
    // 5) 2·3학년: 지금 명단에서 한 학년 아래 같은 이름(한 명일 때만)
    if (s.grade >= 2) {
      const same = current.filter((c) => c.grade === s.grade - 1 && nameKey(c.name) === nameKey(s.name) && c.email && dirOfMail(c.email));
      if (same.length === 1) return found(dirOfMail(same[0].email as string) as IDirStudent, `지난해 ${same[0].grade}-${same[0].cls} 같은 이름`);
      if (same.length > 1)
        return { ...base, why: `지난해 ${s.grade - 1}학년에 같은 이름 학생이 ${same.length}명 있어 고르지 못했습니다.`, candidates: same.map((c) => dirOfMail(c.email as string) as IDirStudent) };
      // 학교 계정 목록에서 같은 이름(표시 이름에 이름이 들어 있음)
      const cand = dir.filter((d) => nameKey(d.displayName).indexOf(nameKey(s.name)) >= 0 && !curByMail[lower(d.userPrincipalName)]);
      return {
        ...base,
        action: input.createUnmatched ? 'create' : 'unmatched',
        how: input.createUnmatched ? '못 찾아 새로 만들기(전입생)' : undefined,
        why: input.createUnmatched ? undefined : '지난해 명단에서 찾지 못했습니다(전입생이면 새로 만들기를 고르세요).',
        candidates: cand.length ? cand.slice(0, 10) : undefined
      };
    }
    // 1학년(신입생)
    return { ...base, action: 'create', how: '신입생' };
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
  const renaming: { [uid: string]: boolean } = {};
  students.forEach((s) => {
    if (s.action === 'rename' && s.userId) renaming[s.userId] = true;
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
  students.forEach((s) => {
    if (s.action !== 'rename' && s.action !== 'create') return;
    const owner = byUpn[s.toUpn];
    if (owner && owner.id !== s.userId && !renaming[owner.id]) {
      s.action = 'conflict';
      s.why = `새 주소 ${s.toUpn}를 다른 계정(${owner.displayName})이 이미 쓰고 있습니다.`;
    }
  });
  // 같은 학년도로 다시 돌리면 주소가 꼬리를 물 수 있다(A→B, B→C). 순서로 풀고, 돌아 물리면(A→B, B→A) 막는다
  const order = renameOrder(students);
  if (order.cycle.length) {
    order.cycle.forEach((s) => {
      s.action = 'conflict';
      s.why = '두 계정의 주소를 서로 맞바꾸는 경우라 앱에서 하지 못합니다. 관리 센터에서 한쪽을 임시 주소로 먼저 바꿔 주세요.';
    });
  }
  // 이름 없는 경우 대비: 학생 계정이 아닌 계정을 찾았으면 막음(선생님 계정 주소를 바꾸면 안 됨)
  students.forEach((s) => {
    if ((s.action === 'rename' || s.action === 'keep') && s.fromUpn && !isStudentUpn(s.fromUpn)) {
      s.action = 'conflict';
      s.why = `찾은 계정 ${s.fromUpn}이 학생 계정 모양(숫자로 시작)이 아니라 바꾸지 않습니다.`;
    }
  });

  // ---- 반 그룹
  const grades = Array.from(new Set(list.map((s) => s.grade))).sort();
  const groups: ISaGroupOp[] = [];
  const groupIssues: ISaPlan['groupIssues'] = [];
  const classes = Array.from(new Set(list.map((s) => classKey(s.grade, s.cls))));
  // 새 명단에 있는 학년의 그룹은 반이 사라졌어도(10반 → 9반) 비워야 하므로 groupOf의 모든 반을 본다
  Object.keys(input.groupOf).forEach((k) => {
    if (classes.indexOf(k) < 0 && grades.indexOf(Number(k.split('-')[0])) >= 0) classes.push(k);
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
      if (!groupEditable(grp)) {
        groupIssues.push({ grade: g, cls: c, text: `'${grp.displayName}'은 메일 그룹(배포 목록)이라 앱에서 회원을 바꿀 수 없습니다. Exchange 관리 센터에서 바꿔 주세요.` });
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
        if ((s.action === 'conflict' || s.action === 'unmatched') && s.userId) hold[s.userId] = true;
      });
      const add = want.filter((s) => !s.userId || !nowIds[s.userId]).map((s) => ({ userId: s.userId, upn: s.toUpn, name: s.name }));
      const remove = now.filter((m) => !wantIds[m.id] && !hold[m.id]).map((m) => ({ userId: m.id, upn: m.userPrincipalName, name: m.displayName || m.userPrincipalName }));
      if (add.length || remove.length) groups.push({ grade: g, cls: c, groupId: grp.id, groupName: grp.displayName, add, remove });
    });

  // ---- 새 명단에 없는 지금 학생(졸업·전출 예상)
  const used: { [id: string]: boolean } = {};
  students.forEach((s) => {
    if (s.userId) used[s.userId] = true;
  });
  const leaving: ISaGraduate[] = [];
  current.forEach((c) => {
    const d = c.email ? dirOfMail(c.email) : undefined;
    if (d && !used[d.id] && grades.indexOf(c.grade + 1) < 0 && c.grade < 3) return; // 다음 학년 명단을 안 올린 학년은 모름
    if (d && !used[d.id]) {
      used[d.id] = true;
      leaving.push({ userId: d.id, upn: d.userPrincipalName, displayName: d.displayName });
    }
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
    groupRemove: p.groups.reduce((t, g) => t + g.remove.length, 0)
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
export const skuLabel = (s: ISaSku): string => `${SKU_NAMES[s.skuPartNumber] || s.skuPartNumber} · 남은 ${Math.max(0, s.enabled - s.consumed)}개`;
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
