/**
 * 선생님 계정 정보 한꺼번에 바꾸기(1.76.0, 그룹·라이선스 1.86.0 — m365Ops.ts): 엑셀(메일·부서·직책·내선·사무실·그룹·라이선스)을 올려
 * Microsoft 365(Entra) 사용자 정보에 반영한다.
 *  - 올린 엑셀 읽기 → 지금 M365 값과 비교(미리 보기) → 관리자가 확인한 뒤 Graph PATCH /users/{id}
 *  - 바꾸기 전에 '바꾸기 전 값'을 앱 설정 폴더 기록 파일에 먼저 남기고(실패하면 바꾸지 않음), 되돌리기를 제공한다
 *  - 위임 권한 User.ReadWrite.All(처음 한 번 관리자 동의)과 로그인한 관리자의 '사용자 관리자' 이상 역할이 필요하다
 *  - 테스트 주소에서는 내 계정만 실제로 바꾸고, 다른 선생님 계정은 바꾼 것처럼만 기록한다
 */
/* eslint-disable require-atomic-updates -- 한 사람 항목(it)은 그 사람을 맡은 작업 하나만 고친다(자바스크립트는 한 줄로 실행) */
import { friendlyError, isStudentAccount, silentScopes } from './graph';
import { writeTemplate } from './newYearTemplate';
import {
  ACCESS_SCOPES,
  AccessKind,
  IAccessChange,
  IAccessData,
  ILicState,
  accessCells,
  accessEmpty,
  accessKey,
  cloneAccess,
  indexGroups,
  memberGroupIds,
  planAccess,
  runAccess,
  skuLeft,
  splitList,
  undoAccess,
  MailOk
} from './m365Ops';

export type AcctField = 'department' | 'jobTitle' | 'businessPhones' | 'officeLocation' | 'surname' | 'givenName' | 'displayName' | 'manager';
export const ACCT_FIELDS: AcctField[] = ['department', 'jobTitle', 'businessPhones', 'officeLocation', 'surname', 'givenName', 'displayName', 'manager'];
export const FIELD_LABEL: Record<AcctField, string> = {
  department: '부서',
  jobTitle: '직함',
  businessPhones: '사무실 전화',
  officeLocation: '사무실',
  surname: '성',
  givenName: '이름(성 빼고)',
  displayName: '표시 이름',
  manager: '관리자(매니저)'
};
/** Microsoft 365가 받는 최대 글자 수 */
export const FIELD_MAX: Record<AcctField, number> = { department: 64, jobTitle: 128, businessPhones: 64, officeLocation: 128, surname: 64, givenName: 64, displayName: 256, manager: 256 };
/** 지울 수 없는 칸(Microsoft 365가 꼭 있어야 하는 값) */
const NO_CLEAR: AcctField[] = ['displayName'];

export const USER_WRITE_SCOPE = 'https://graph.microsoft.com/User.ReadWrite.All';
export const ACCT_HISTORY_FILE = '계정 정보 바꾸기 기록.json';
export const ACCT_SHEET = '선생님 계정 정보';
/** 1.94: '이름' 칸은 표시 이름과 겹쳐 뺌(예전 양식의 '이름'·'이름(확인용)' 칸은 확인용으로만 읽음) */
/** 1.96: '관리자(매니저)' 칸 = 그 분의 관리자(상사) 메일. 일반 PATCH가 아니라 manager 연결로 바꾼다 */
export const ACCT_HEADERS = ['메일', '성', '이름(성 빼고)', '표시 이름', '부서', '직함', '사무실 전화', '사무실', '관리자(매니저)'];
/** 그룹·라이선스 칸(1.86.0)과 앱이 읽지 않는 참고 칸 */
export const ACCT_ACCESS_HEADERS = ['그룹', '라이선스'];
export const ACCT_NOTE_HEADER = '참고(앱이 바꾸지 않는 그룹·라이선스)';
/** 양식을 받을 때의 목록(지우지 않음): 그 뒤 새로 들어간 그룹·라이선스를 빼지 않기 위해 */
export const ACCT_BASE_HEADERS = ['처음 그룹(고치지 마세요)', '처음 라이선스(고치지 마세요)'];
/** 이 글자만 적으면 그 칸의 값을 지운다(빈 칸은 '그대로 둠') */
export const CLEAR_MARKS = ['-', '지움', '(지움)', '지우기'];
/** 엑셀·한글 입력에서 빼기 대신 들어오기 쉬운 글자 */
const DASH_LIKE = /^[-－‐‑‒–—―−ㅡ\u1173]$/;
/** 개인 휴대폰 칸은 사무실 전화로 올리지 않는다 */
const PERSONAL_PHONE = /휴대|핸드폰|핸폰|모바일|mobile|개인|보호자|자택|집/i;
/** 기록 수 상한(되돌린 기록·테스트 기록부터 지운다) */
const HISTORY_MAX = 20;
const MAX_ROWS = 2000;
/** 다른 관리자가 시작한 바꾸기를 '진행 중'으로 보는 시간 */
export const RUN_LOCK_MS = 30 * 60 * 1000;

export type AcctValues = Record<AcctField, string>;

export interface IAcctUser {
  id: string;
  displayName: string;
  mail?: string | null;
  userPrincipalName: string;
  department?: string | null;
  jobTitle?: string | null;
  businessPhones?: string[] | null;
  officeLocation?: string | null;
  givenName?: string | null;
  surname?: string | null;
  accountEnabled?: boolean | null;
  onPremisesSyncEnabled?: boolean | null;
  usageLocation?: string | null;
  assignedLicenses?: { skuId: string; disabledPlans?: string[] }[] | null;
  licenseAssignmentStates?: ILicState[] | null;
  /** 관리자(매니저). undefined = 읽지 못함(모름), null = 없음 */
  manager?: IAcctManager | null;
}

export interface IAcctManager {
  id: string;
  mail?: string | null;
  userPrincipalName?: string | null;
  displayName?: string | null;
}

/** 관리자(매니저) 메일(소문자). 모르면·없으면 '' */
export const managerMail = (m: IAcctManager | null | undefined): string => (m ? String(m.mail || m.userPrincipalName || '').trim().toLowerCase() : '');
/** 한 사람을 다시 읽을 때 관리자도 함께 */
export const MANAGER_EXPAND = '$expand=manager($select=id,mail,userPrincipalName,displayName)';

export const USER_SELECT =
  'id,displayName,givenName,surname,mail,userPrincipalName,department,jobTitle,businessPhones,officeLocation,accountEnabled,onPremisesSyncEnabled,usageLocation,assignedLicenses,licenseAssignmentStates';

export interface IAcctRow {
  /** 엑셀 줄 번호(1부터) */
  row: number;
  name: string;
  mail: string;
  /** 바꿀 값. '' = 지우기. 빈 칸(그대로 둠)인 항목은 없음 */
  set: Partial<AcctValues>;
  /** 칸은 있는데 비어 있는 항목('빈 칸은 지우기'를 고르면 지운다) */
  blank: AcctField[];
  /** 그룹 칸(없음 = 빈 칸이라 그대로, [] = '-'라 모두 빼기) */
  groups?: string[];
  /** 라이선스 칸(그룹 칸과 같은 규칙) */
  licenses?: string[];
  /** 양식을 받을 때의 목록('처음 그룹'·'처음 라이선스' 칸). 칸이 없으면 undefined */
  groupsBase?: string[];
  licensesBase?: string[];
}

export interface IAcctIssue {
  level: 'error' | 'warn';
  row?: number;
  mail?: string;
  text: string;
}

export interface IAcctParsed {
  sheet: string;
  fields: AcctField[];
  /** 그룹·라이선스 칸 */
  access?: AccessKind[];
  rows: IAcctRow[];
  issues: IAcctIssue[];
  /** 숨긴 줄이라 건너뛴 줄 수 */
  hiddenSkipped?: number;
  /** 숨긴 줄에 있던 메일(엑셀에 없는 분 목록에서 뺀다) */
  hiddenMails?: string[];
}

export interface IAcctChange {
  row: number;
  /** 엑셀에 적힌 이름 */
  name: string;
  mail: string;
  userId: string;
  displayName: string;
  /** 바꾸기 전 값(네 항목 모두) */
  before: AcctValues;
  /** 바꿀 항목만 */
  after: Partial<AcctValues>;
  /** 바꾸기 전 내선 목록 전체(되돌릴 때 그대로) */
  beforePhones?: string[];
  /** 그룹·라이선스 넣기·빼기 */
  access?: IAccessChange;
  /** 관리자 메일 → 계정 id(바꿀 관리자·바꾸기 전 관리자, 되돌릴 때도 씀) */
  managerIds?: { [mail: string]: string };
  warnings: string[];
}

export interface IAcctPlan {
  changes: IAcctChange[];
  /** 적힌 값이 지금과 같아 바꿀 것이 없는 사람 수 */
  same: number;
  issues: IAcctIssue[];
  fields: AcctField[];
  access?: AccessKind[];
  /** 엑셀에 없는 교직원 계정(이름순) */
  missing: { name: string; mail: string }[];
  /** 빈 칸이라 예전 값이 남는 칸 수(빈 칸은 지우기를 고르지 않았을 때) */
  keptBlank: number;
}

/** partial = 그룹·라이선스 중 일부만 됨 */
export type AcctResult = 'ok' | 'fail' | 'simulated' | 'unverified' | 'partial';

export interface IAcctItem {
  userId: string;
  mail: string;
  name: string;
  before: AcctValues;
  after: Partial<AcctValues>;
  beforePhones?: string[];
  /** 관리자 메일 → 계정 id */
  managerIds?: { [mail: string]: string };
  /** 관리자(매니저) 바꾸기 결과(실패면 다른 칸만 바뀜) */
  managerResult?: AcctResult;
  /** 그룹·라이선스(각 항목에 결과·되돌리기 결과가 붙는다) */
  access?: IAccessChange;
  result?: AcctResult;
  /** 부서·직책·내선·사무실(사용 위치 포함) 바꾸기 결과. 1.86.0 전 기록에는 없음(result가 그 결과) */
  fieldsResult?: AcctResult;
  error?: string;
  /** 되돌리기 결과 */
  undo?: 'ok' | 'fail' | 'simulated' | 'skipped' | 'none';
  undoNote?: string;
}

export interface IAcctRun {
  at: string;
  by: string;
  byMail: string;
  /** 테스트 주소에서 실행(내 계정 말고는 실제로 바꾸지 않음) */
  test?: boolean;
  status: 'running' | 'done' | 'failed';
  items: IAcctItem[];
  rolledBackAt?: string;
  rolledBackBy?: string;
  /** 되돌리기를 시작했지만 끝을 기록하지 못함 */
  rollingBack?: boolean;
  /** 되돌리기를 시작한 때·사람(잠금 계산용) */
  rollStartedAt?: string;
  rollBy?: string;
}

export interface IAcctHistory {
  runs: IAcctRun[];
}

// ---------------------------------------------------------------- 엑셀 읽기

const norm = (s: string): string => String(s || '').replace(/\s/g, '').toLowerCase();

/** 머리글 → 항목. 이름·메일은 따로 */
export function headerField(h: string): AcctField | AccessKind | 'groupsBase' | 'licensesBase' | 'name' | 'mail' | undefined {
  const t = norm(h).replace(/[()（）]/g, '');
  if (!t) return undefined;
  if (/^(처음|받을때|원래|기준)그룹/.test(t)) return 'groupsBase';
  if (/^(처음|받을때|원래|기준)(라이선스|라이센스)/.test(t)) return 'licensesBase';
  if (/^(그룹|소속그룹|그룹소속|그룹팀|팀그룹|그룹명|그룹이름|그룹목록|보안그룹|groups?)$/.test(t)) return 'groups';
  if (/^(라이선스|라이센스|라이선스목록|라이센스목록|사용권|licenses?)$/.test(t)) return 'licenses';
  if (/^(학교)?(이메일|메일|e-?mail|계정|아이디|upn|메일주소|이메일주소|학교메일|계정메일)$/.test(t)) return 'mail';
  if (/^(이름|이름확인용|성명|교사|교사명|선생님|성함)$/.test(t)) return 'name';
  if (/^(표시이름|표시명|displayname)$/.test(t)) return 'displayName';
  if (/^(관리자|관리자매니저|매니저|매니저관리자|상사|관리자메일|매니저메일|상사메일|관리자매니저메일|manager|managermail)$/.test(t)) return 'manager';
  if (/^(성|성씨|surname|lastname)$/.test(t)) return 'surname';
  if (/^(이름성빼고|이름성제외|성뺀이름|이름만|givenname|firstname)$/.test(t)) return 'givenName';
  // '사무실 전화'처럼 전화가 들어가면 사무실보다 내선이 먼저
  if (/내선|전화/.test(t)) return PERSONAL_PHONE.test(t) ? undefined : 'businessPhones';
  if (/^(부서|소속|업무부서|소속부서|부서명)$/.test(t)) return 'department';
  if (/^(직책|직위|직함|직급|보직)$/.test(t)) return 'jobTitle';
  if (/^(사무실|사무실위치|근무장소|근무처|교무실|근무위치|위치|자리|업무공간)$/.test(t)) return 'officeLocation';
  return undefined;
}

/** 칸 값 정리: 앞뒤 공백·줄바꿈을 한 칸으로 */
export function cleanValue(v: string): string {
  // 전각 영문·숫자·기호(！~～)만 반각으로. NFKC는 ㆍ·① 같은 글자를 바꿔 쓰지 않는다
  return String(v === undefined || v === null ? '' : v)
    .replace(/[\uff01-\uff5e]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xfee0))
    .replace(/\u3000/g, ' ')
    .replace(/[ ​﻿]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export const isClearMark = (v: string): boolean => {
  const t = cleanValue(v);
  return CLEAR_MARKS.indexOf(t) >= 0 || DASH_LIKE.test(t);
};

const MAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/** 메일 칸 정리: mailto:, <...>, 이름 <메일> 꼴도 받는다 */
export function cleanMail(v: string): string {
  let s = cleanValue(v).replace(/^mailto:/i, '');
  const m = /<([^>]+)>/.exec(s);
  if (m) s = m[1];
  return s.trim().toLowerCase();
}

/** 내선 값 모양 확인(숫자·+·-·괄호·공백만). 아니면 경고 문구 */
export function phoneWarning(v: string): string | undefined {
  if (!v) return undefined;
  if (!/^[0-9+\-() .~#*]+$/.test(v) && !/^(내선|ext\.?)\s*[0-9\- ]+$/i.test(v)) return `사무실 전화 '${v}'에 숫자가 아닌 글자가 있습니다. 전화번호 칸에 그대로 저장됩니다.`;
  if (!/\d/.test(v)) return `사무실 전화 '${v}'에 숫자가 없습니다.`;
  return undefined;
}

/** 시트(이미 글자 배열로 읽은 것) 하나에서 머리글 줄 찾기: 메일 칸이 있는 첫 줄(15줄 안) */
export function findAcctHeader(rows: string[][]): number {
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const fs = (rows[r] || []).map(headerField);
    if (fs.indexOf('mail') >= 0 && fs.some((f) => !!f && f !== 'mail' && f !== 'name')) return r;
  }
  return -1;
}

/** 여러 시트 중 계정 정보 시트 고르기('작성 방법' 시트 등은 건너뜀) */
export interface IAcctSheet {
  name: string;
  rows: string[][];
  /** 숨긴 줄 번호(0부터, rows의 줄 번호) */
  hidden?: number[];
}

export function pickAcctSheet(sheets: IAcctSheet[]): (IAcctSheet & { header: number }) | undefined {
  for (const s of sheets) {
    const h = findAcctHeader(s.rows);
    if (h >= 0) return { ...s, header: h };
  }
  return undefined;
}

export function parseAcctSheets(sheets: IAcctSheet[]): IAcctParsed {
  const pick = pickAcctSheet(sheets);
  if (!pick) {
    return {
      sheet: '',
      fields: [],
      rows: [],
      issues: [
        {
          level: 'error',
          text: "메일 칸과 바꿀 칸(부서·직함·사무실 전화·사무실·성·이름(성 빼고)·표시 이름·관리자(매니저)·그룹·라이선스 중 하나 이상)이 있는 머리글 줄을 찾지 못했습니다. '빈 양식'으로 받은 양식에 적어 올려 주세요."
        }
      ]
    };
  }
  const head = pick.rows[pick.header];
  const colOf: { [k: string]: number[] } = {};
  head.forEach((h, i) => {
    const f = headerField(h);
    if (f) (colOf[f] = colOf[f] || []).push(i);
  });
  const issues: IAcctIssue[] = [];
  Object.keys(colOf).forEach((k) => {
    if (colOf[k].length > 1) {
      const label =
        k === 'mail' ? '메일' : k === 'name' ? '이름' : k === 'groups' ? '그룹' : k === 'licenses' ? '라이선스' : k === 'groupsBase' ? '처음 그룹' : k === 'licensesBase' ? '처음 라이선스' : FIELD_LABEL[k as AcctField];
      issues.push({ level: 'error', text: `'${label}' 칸이 ${colOf[k].length}개입니다(${colOf[k].map((c) => `'${head[c]}'`).join(', ')}). 하나만 남기고 지운 뒤 다시 올려 주세요.` });
    }
  });
  const fields = ACCT_FIELDS.filter((f) => colOf[f]);
  const access = (['groups', 'licenses'] as AccessKind[]).filter((k) => colOf[k]);
  const mailCol = colOf.mail[0];
  const nameCol = colOf.name ? colOf.name[0] : -1;
  const out: IAcctRow[] = [];
  const firstRow: { [mail: string]: number } = {};
  const dupReported: { [mail: string]: boolean } = {};
  const body = pick.rows.slice(pick.header + 1);
  const hidden: { [r: number]: boolean } = {};
  (pick.hidden || []).forEach((r) => (hidden[r] = true));
  let hiddenSkipped = 0;
  const hiddenMails: string[] = [];
  if (body.length > MAX_ROWS) issues.push({ level: 'error', text: `줄이 너무 많습니다(${body.length}줄). 한 번에 ${MAX_ROWS}줄까지 올릴 수 있습니다.` });
  body.slice(0, MAX_ROWS).forEach((cells, i) => {
    const rowNo = pick.header + 2 + i;
    const get = (c: number): string => (c >= 0 ? cleanValue(cells[c] || '') : '');
    if (hidden[pick.header + 1 + i]) {
      if (cells.some((x) => cleanValue(x || ''))) hiddenSkipped++;
      const hm = cleanMail(get(mailCol));
      if (hm) hiddenMails.push(hm);
      return;
    }
    const rawMail = get(mailCol);
    const name = get(nameCol);
    const set: Partial<AcctValues> = {};
    const blank: AcctField[] = [];
    let broken = '';
    fields.forEach((f) => {
      const v = get(colOf[f][0]);
      if (!v) {
        blank.push(f);
        return;
      }
      if (/\[object Object\]|^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NULL!|NUM!)$/.test(v)) broken = FIELD_LABEL[f];
      set[f] = isClearMark(v) ? '' : f === 'manager' ? cleanMail(v) : v;
      if (set[f] === '' && NO_CLEAR.indexOf(f) >= 0) delete set[f];
    });
    // 그룹·라이선스: 줄바꿈도 나누는 표시라 원래 글자로 나눈다
    const lists: { groups?: string[]; licenses?: string[] } = {};
    access.forEach((k) => {
      const raw = String(cells[colOf[k][0]] === undefined || cells[colOf[k][0]] === null ? '' : cells[colOf[k][0]]);
      const v = cleanValue(raw);
      if (!v) return;
      if (/\[object Object\]|^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NULL!|NUM!)$/.test(v)) broken = k === 'groups' ? '그룹' : '라이선스';
      lists[k] = isClearMark(v) ? [] : splitList(raw).map(cleanValue).filter((x) => !!x && !isClearMark(x));
    });
    const filled = Object.keys(set).length > 0 || !!lists.groups || !!lists.licenses;
    // 양식을 받을 때의 목록(칸이 있으면 빈 칸도 '없었음')
    const bases: { groupsBase?: string[]; licensesBase?: string[] } = {};
    (['groupsBase', 'licensesBase'] as const).forEach((k) => {
      if (!colOf[k]) return;
      const raw = String(cells[colOf[k][0]] === undefined || cells[colOf[k][0]] === null ? '' : cells[colOf[k][0]]);
      bases[k] = splitList(raw).map(cleanValue).filter((x) => !!x && !isClearMark(x));
    });
    if (!rawMail && !name && !filled) return; // 빈 줄
    if (!rawMail) {
      if (filled || name) issues.push({ level: 'error', row: rowNo, text: `엑셀 ${rowNo}줄${name ? `(${name})` : ''}: 메일이 비어 있어 누구 계정인지 알 수 없습니다.` });
      return;
    }
    const mail = cleanMail(rawMail);
    if (!MAIL_RE.test(mail)) {
      issues.push({ level: 'error', row: rowNo, mail: rawMail, text: `엑셀 ${rowNo}줄: '${rawMail}'은(는) 메일 주소 모양이 아닙니다.` });
      return;
    }
    if (firstRow[mail]) {
      if (!dupReported[mail]) {
        dupReported[mail] = true;
        issues.push({ level: 'error', row: rowNo, mail, text: `${mail}이(가) ${firstRow[mail]}줄과 ${rowNo}줄에 두 번 있습니다. 한 줄만 남겨 주세요(둘 다 바꾸지 않음).` });
      }
      return;
    }
    firstRow[mail] = rowNo;
    if (broken) {
      issues.push({ level: 'error', row: rowNo, mail, text: `엑셀 ${rowNo}줄(${name || mail}): ${broken} 칸이 수식 오류입니다. 값으로 붙여넣기 해 주세요.` });
      return;
    }
    if (set.manager && !MAIL_RE.test(set.manager)) {
      issues.push({ level: 'warn', row: rowNo, mail, text: `엑셀 ${rowNo}줄(${name || mail}): 관리자(매니저) 칸 '${set.manager}'은(는) 메일 주소 모양이 아니라 관리자 칸만 바꾸지 않습니다. 매니저의 학교 메일을 적어 주세요.` });
      delete set.manager;
    }
    fields.forEach((f) => {
      const v = set[f];
      if (v && v.length > FIELD_MAX[f]) {
        issues.push({ level: 'error', row: rowNo, mail, text: `엑셀 ${rowNo}줄(${name || mail}): ${FIELD_LABEL[f]}이(가) 너무 깁니다(${v.length}자, 최대 ${FIELD_MAX[f]}자).` });
      }
    });
    out.push({ row: rowNo, name, mail, set, blank, ...lists, ...(lists.groups ? { groupsBase: bases.groupsBase } : {}), ...(lists.licenses ? { licensesBase: bases.licensesBase } : {}) });
  });
  // 두 번 나온 메일은 첫 줄도 빼고, 너무 긴 값이 있는 줄도 뺀다
  const bad: { [mail: string]: boolean } = {};
  issues.forEach((x) => {
    if (x.level === 'error' && x.mail) bad[x.mail] = true;
  });
  if (!fields.length && !access.length) issues.push({ level: 'error', text: '바꿀 칸(부서·직함·사무실 전화·사무실·성·이름(성 빼고)·표시 이름·관리자(매니저)·그룹·라이선스)이 없습니다.' });
  if (hiddenSkipped) issues.push({ level: 'warn', text: `숨긴 줄 ${hiddenSkipped}개는 건너뛰었습니다. 바꾸려면 엑셀에서 숨기기·필터를 풀고 다시 올려 주세요.` });
  return {
    sheet: pick.name,
    fields,
    access: access.length ? access : undefined,
    rows: out.filter((r) => !bad[r.mail]),
    issues,
    hiddenSkipped: hiddenSkipped || undefined,
    hiddenMails: hiddenMails.length ? hiddenMails : undefined
  };
}

// ---------------------------------------------------------------- 비교

export function valuesOf(u: IAcctUser): AcctValues {
  const phones = Array.isArray(u.businessPhones) ? u.businessPhones.filter((p) => !!p) : [];
  // 바꾸기 전 값은 원래 글자 그대로(앞뒤 공백만 뺌) 기록해, 되돌릴 때 원래 값이 돌아가게 한다
  return {
    department: String(u.department || '').trim(),
    jobTitle: String(u.jobTitle || '').trim(),
    businessPhones: String(phones[0] || '').trim(),
    officeLocation: String(u.officeLocation || '').trim(),
    surname: String(u.surname || '').trim(),
    givenName: String(u.givenName || '').trim(),
    displayName: String(u.displayName || '').trim(),
    manager: managerMail(u.manager)
  };
}

/** 이름 비교(띄어쓰기·괄호 안 교과 무시) */
function sameName(a: string, b: string): boolean {
  const n = (s: string): string => norm(s).replace(/\(.*?\)/g, '');
  const x = n(a);
  const y = n(b);
  if (!x || !y) return true;
  return x === y || x.indexOf(y) >= 0 || y.indexOf(x) >= 0;
}

export function indexUsers(users: IAcctUser[]): { [mail: string]: IAcctUser[] } {
  const by: { [mail: string]: IAcctUser[] } = {};
  users.forEach((u) => {
    const keys: string[] = [];
    [u.mail, u.userPrincipalName].forEach((k) => {
      const m = (k || '').trim().toLowerCase();
      if (m && keys.indexOf(m) < 0) keys.push(m);
    });
    keys.forEach((k) => (by[k] = (by[k] || []).concat([u])));
  });
  return by;
}

/**
 * 학생 계정인지(13회차 g2, R13C-5): 로그인 주소·계정 메일·엑셀에 적은 메일 중 하나라도 학생 모양이면 학생.
 * 실행(runAccess·undoAccess)은 엑셀 메일로 학생을 막으므로 미리 보기도 같은 기준으로 막아 '실행 때 실패'가 없게 한다
 */
function studentLike(u: Pick<IAcctUser, 'userPrincipalName' | 'mail'>, rowMail?: string): boolean {
  return isStudentAccount(u.userPrincipalName) || isStudentAccount(u.mail || undefined) || isStudentAccount(rowMail);
}

/** 엑셀에 그룹·라이선스 칸이 있고 값이 적힌 줄이 있는지(있으면 그룹·라이선스를 읽어야 함) */
export const needsAccess = (p: IAcctParsed): boolean => p.rows.some((r) => !!r.groups || !!r.licenses);

export interface IAcctPlanOpts {
  blankClears?: boolean;
  access?: IAccessData;
  meId?: string;
  /** 미리 보기에서 체크를 푼 계정(라이선스 수 계산에서 뺀다) */
  skipIds?: { [userId: string]: boolean };
  /** 메일 그룹 자동 실행기로 바꿔도 되는 그룹 */
  mailOk?: MailOk;
}

export function buildAcctPlan(parsed: IAcctParsed, users: IAcctUser[], opts: IAcctPlanOpts = {}): IAcctPlan {
  const issues = parsed.issues.slice();
  const idx = opts.access ? indexGroups(opts.access.groups) : undefined;
  const by = indexUsers(users);
  // 라이선스 수: 먼저 모든 줄에서 빠지는 수를 더한 뒤(실행도 빼기를 먼저 함) 주는 줄을 차례로 센다
  const left = skuLeft(opts.access ? opts.access.skus : []);
  const skippedKinds: { [k: string]: boolean } = {};
  if (opts.access) {
    // 실제로 바꿀 수 있는 줄(오류 없는 줄)에서 빠지는 수만 더한다
    const seen: { [id: string]: number } = {};
    parsed.rows.forEach((r) => {
      const f = by[r.mail] || [];
      if (f.length === 1) seen[f[0].id] = (seen[f[0].id] || 0) + 1;
    });
    parsed.rows.forEach((r) => {
      const f = by[r.mail] || [];
      if (f.length !== 1 || !r.licenses || seen[f[0].id] > 1 || (opts.skipIds && opts.skipIds[f[0].id])) return;
      const u = f[0];
      if (/#EXT#/i.test(u.userPrincipalName) || studentLike(u, r.mail) || u.onPremisesSyncEnabled) return;
      const pa = planAccess(u, { groups: r.groups, licenses: r.licenses }, opts.access, idx, {
        base: { groups: r.groupsBase, licenses: r.licensesBase },
        isMe: u.id === opts.meId,
        mailOk: opts.mailOk
      });
      if (pa.errors.length) return;
      Object.keys(pa.freed).forEach((k) => (left[k] = (left[k] || 0) + pa.freed[k]));
    });
  }
  const changes: IAcctChange[] = [];
  const takenBy: { [id: string]: number } = {};
  let same = 0;
  let keptBlank = 0;
  const seenIds: { [id: string]: boolean } = {};
  let managerUnknown = 0;
  parsed.rows.forEach((r) => {
    const label = `엑셀 ${r.row}줄(${r.name || r.mail})`;
    const found = by[r.mail] || [];
    if (!found.length) {
      issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: ${r.mail} 계정을 Microsoft 365에서 찾지 못했습니다. 메일 주소를 확인해 주세요.` });
      return;
    }
    if (found.length > 1) {
      issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: ${r.mail}을(를) 쓰는 계정이 ${found.length}개라 어느 계정인지 정할 수 없습니다.` });
      return;
    }
    const u = found[0];
    if (/#EXT#/i.test(u.userPrincipalName)) {
      issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: 학교 밖 손님(게스트) 계정이라 바꾸지 않습니다.` });
      return;
    }
    if (studentLike(u, r.mail)) {
      issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: 학생 계정이라 바꾸지 않습니다.` });
      return;
    }
    if (u.onPremisesSyncEnabled) {
      issues.push({
        level: 'error',
        row: r.row,
        mail: r.mail,
        text: `${label}: 학교 서버(Active Directory)에서 받아 오는 계정이라 Microsoft 365에서 바꿀 수 없습니다. 학교 서버에서 바꿔 주세요.`
      });
      return;
    }
    if (takenBy[u.id]) {
      issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: ${takenBy[u.id]}줄과 같은 계정입니다(메일과 로그인 주소를 따로 적음). 한 줄만 남겨 주세요.` });
      return;
    }
    takenBy[u.id] = r.row;
    seenIds[u.id] = true;
    const before = valuesOf(u);
    const after: Partial<AcctValues> = {};
    (Object.keys(r.set) as AcctField[]).forEach((f) => {
      const v = r.set[f] as string;
      // 지금 값도 엑셀 값처럼 정리해 견줌(전각·겹친 공백만 다른 값을 '바뀜'으로 보지 않게)
      if (v !== before[f] && v !== cleanValue(String(before[f] || ''))) after[f] = v;
    });
    (r.blank || []).forEach((f) => {
      // 관리자(매니저)는 사람 연결이라 그룹처럼 빈 칸이면 늘 그대로('-'로만 지움)
      if (!before[f] || NO_CLEAR.indexOf(f) >= 0 || f === 'manager') return;
      if (opts.blankClears) after[f] = '';
      else keptBlank++;
    });
    // 관리자(매니저): 메일로 계정을 찾아 id를 남긴다(바꾸기·되돌리기에 씀)
    let managerIds: { [mail: string]: string } | undefined;
    if ('manager' in r.set && u.manager === undefined) {
      // 같은 까닭이라 줄마다 알리지 않고 끝에 한 번에
      if ('manager' in after) managerUnknown++;
      delete after.manager;
    }
    if ('manager' in after) {
      const mm = after.manager as string;
      let problem = '';
      const cand = mm ? (by[mm] || []).filter((x, i, a) => a.indexOf(x) === i) : [];
      if (mm && cand.length === 1 && u.manager && u.manager.id === cand[0].id) delete after.manager; // 로그인 주소로 적은 지금 매니저
      else if (mm) {
        problem = !cand.length
          ? `관리자(매니저) ${mm} 계정을 Microsoft 365에서 찾지 못했습니다. 학교 메일이 맞는지 확인해 주세요.`
          : cand.length > 1
            ? `관리자(매니저) ${mm}을(를) 쓰는 계정이 ${cand.length}개라 누구인지 정할 수 없습니다.`
            : cand[0].id === u.id
              ? '자기 자신을 관리자(매니저)로 정할 수 없습니다.'
              : /#EXT#/i.test(cand[0].userPrincipalName)
                ? `관리자(매니저) ${mm}은(는) 학교 밖 손님(게스트) 계정입니다.`
                : isStudentAccount(cand[0].userPrincipalName)
                  ? `관리자(매니저) ${mm}은(는) 학생 계정입니다.`
                  : cand[0].accountEnabled === false
                    ? `관리자(매니저) ${mm}은(는) 로그인이 막힌(사용 중지) 계정입니다.`
                    : '';
        if (!problem) {
          // 지금 값과 같은 모양(메일, 없으면 로그인 주소)으로 기록해 확인·되돌리기가 맞게
          const norm = managerMail(cand[0]);
          after.manager = norm;
          managerIds = { [norm]: cand[0].id };
        }
      }
      if (problem) {
        delete after.manager;
        issues.push({ level: 'warn', row: r.row, mail: r.mail, text: `${label}: ${problem} 관리자 칸만 바꾸지 않습니다(다른 칸은 바꿈).` });
      } else if ('manager' in after && u.manager) managerIds = { ...(managerIds || {}), [before.manager]: u.manager.id };
    }
    let access: IAccessChange | undefined;
    const accWarn: string[] = [];
    if (r.groups || r.licenses) {
      const counted = !(opts.skipIds && opts.skipIds[u.id]);
      const pa = planAccess(u, { groups: r.groups, licenses: r.licenses }, opts.access, idx, {
        left: counted ? left : undefined,
        base: { groups: r.groupsBase, licenses: r.licensesBase },
        isMe: u.id === opts.meId,
        mailOk: opts.mailOk
      });
      pa.skipped.forEach((k) => (skippedKinds[k] = true));
      if (counted) Object.keys(pa.used).forEach((k) => (left[k] = (left[k] || 0) - pa.used[k]));
      if (pa.errors.length) {
        pa.errors.forEach((t) => issues.push({ level: 'error', row: r.row, mail: r.mail, text: `${label}: ${t}` }));
        return;
      }
      access = pa.access;
      accWarn.push(...pa.warnings);
    }
    if (!Object.keys(after).length && !access) {
      same++;
      // 바꿀 것은 없어도 알릴 것(빠진 그룹 다시 안 넣음 등)은 보여 준다
      accWarn.forEach((w) => issues.push({ level: 'warn', row: r.row, mail: r.mail, text: `${label}: ${w}` }));
      return;
    }
    const phones = Array.isArray(u.businessPhones) ? u.businessPhones.filter((p) => !!p) : [];
    const warnings: string[] = [];
    if (after.displayName) warnings.push(`표시 이름이 '${before.displayName}' → '${after.displayName}'(으)로 바뀝니다. 시간표·명단의 선생님 이름과 같아야 앱이 그 선생님을 찾습니다.`);
    if (r.name && !sameName(r.name, u.displayName)) warnings.push(`엑셀 이름 '${r.name}'과 계정 이름 '${u.displayName}'이 다릅니다. 메일이 맞는지 확인해 주세요.`);
    if (u.accountEnabled === false) warnings.push('로그인이 막힌(사용 중지) 계정입니다.');
    if (after.businessPhones) {
      const w = phoneWarning(after.businessPhones);
      if (w) warnings.push(w);
    }
    if ('businessPhones' in after && phones.length > 1)
      warnings.push(after.businessPhones ? `사무실 전화가 ${phones.length}개(${phones.join(', ')}) 있습니다. 바꾸면 하나만 남습니다.` : `사무실 전화 ${phones.length}개(${phones.join(', ')})가 모두 지워집니다.`);
    if (opts.blankClears && !Object.keys(r.set).length && r.blank.length && !r.groups && !r.licenses) warnings.push('엑셀의 칸이 모두 비어 있어 이 분의 값이 모두 지워집니다.');
    warnings.push(...accWarn);
    warnings.forEach((w) => issues.push({ level: 'warn', row: r.row, mail: r.mail, text: `${label}: ${w}` }));
    changes.push({ row: r.row, name: r.name, mail: r.mail, userId: u.id, displayName: u.displayName, before, after, beforePhones: phones.length > 1 ? phones : undefined, access, managerIds, warnings });
  });
  // 엑셀에 없는 교직원(오류로 빠진 줄의 메일도 '있음'으로 본다)
  const listed: { [mail: string]: boolean } = {};
  parsed.rows.forEach((r) => (listed[r.mail] = true));
  (parsed.hiddenMails || []).forEach((m) => (listed[m] = true));
  issues.forEach((x) => {
    if (x.mail) listed[cleanMail(x.mail)] = true;
  });
  const missing = staffAccounts(users)
    .filter((u) => !seenIds[u.id] && !listed[(u.mail || '').toLowerCase()] && !listed[u.userPrincipalName.toLowerCase()])
    .map((u) => ({ name: u.displayName, mail: (u.mail || u.userPrincipalName).toLowerCase() }));
  if (managerUnknown) issues.push({ level: 'warn', text: `지금 관리자(매니저)를 읽지 못해 ${managerUnknown}명의 관리자 칸은 바꾸지 않습니다(다른 칸은 바꿈). 잠시 뒤 이 화면을 나갔다 다시 들어와 파일을 다시 올리면 바뀝니다.` });
  const sk = Object.keys(skippedKinds).map((k) => (k === 'groups' ? '그룹' : '라이선스'));
  if (sk.length) {
    const why = opts.access ? [opts.access.groupError, opts.access.skuError].filter((x) => !!x)[0] || '' : '';
    issues.push({ level: 'warn', text: `${sk.join('·')}을(를) 읽지 못해 이번에는 ${sk.join('·')} 칸을 바꾸지 않습니다(다른 칸은 바꿈). ${why}`.trim() });
  }
  // 줄 순서대로(줄 없는 파일 전체 문제는 맨 앞)
  const ordered = issues.map((x, i) => ({ x, i })).sort((a, b) => (a.x.row || 0) - (b.x.row || 0) || a.i - b.i).map((o) => o.x);
  return { changes, same, issues: ordered, fields: parsed.fields, access: parsed.access, missing: parsed.fields.length || (parsed.access || []).length ? missing : [], keptBlank };
}


export const hasAcctErrors = (p: { issues: IAcctIssue[] }): boolean => p.issues.some((x) => x.level === 'error');

/** 바꿀 항목 수(사람 × 항목) */
export const fieldCount = (changes: { after: Partial<AcctValues> }[]): number => changes.reduce((n, c) => n + Object.keys(c.after).length, 0);

/** PATCH 본문(바꿀 항목만). 빈 값은 지우기(null, 내선은 빈 목록). usageLocation: 라이선스를 주려고 사용 위치를 정할 때 */
export function patchBody(after: Partial<AcctValues>, usageLocation?: string): Record<string, unknown> {
  const b: Record<string, unknown> = {};
  if (usageLocation) b.usageLocation = usageLocation;
  (Object.keys(after) as AcctField[]).forEach((f) => {
    const v = after[f] as string;
    if (f === 'manager') return; // 관리자는 PATCH가 아니라 manager 연결(setManager)
    if (f === 'businessPhones') b.businessPhones = v ? [v] : [];
    else b[f] = v || null;
  });
  return b;
}

/** 미리 본 계획과 다시 읽은 계획이 같은지(사람·항목·값) */
export function samePlan(a: IAcctChange[], b: IAcctChange[]): boolean {
  const key = (l: IAcctChange[]): string =>
    l
      .map((c) => `${c.userId}|${ACCT_FIELDS.map((f) => (f in c.after ? `${f}=${c.after[f]}<${c.before[f]}` : '')).join('|')}|${accessKey(c.access)}`)
      .sort()
      .join('\n');
  return key(a) === key(b);
}

// ---------------------------------------------------------------- 기록

export function runsOf(h: IAcctHistory | undefined): IAcctRun[] {
  return h && Array.isArray(h.runs) ? h.runs : [];
}

export function upsertRun(list: IAcctRun[], r: IAcctRun): IAcctRun[] {
  return trimRuns([r].concat(list.filter((x) => x.at !== r.at)));
}

/**
 * 지금 파일의 기록(latest)에 이 기록(r)만 넣거나 바꾼다(at이 같은 것, 있으면 그 자리에서). 긴 작업 중에 다른 관리자가
 * 저장한 기록을 지우지 않게, 중간·끝 저장은 늘 최신 기록을 다시 읽어 이것으로 합친다.
 */
export function mergeRun(latest: IAcctRun[], r: IAcctRun): IAcctRun[] {
  return latest.some((x) => x.at === r.at) ? latest.map((x) => (x.at === r.at ? r : x)) : upsertRun(latest, r);
}

/** 최신 기록을 다시 읽어 이 기록만 바꿔 넣고 저장한다. 다시 읽지 못하면 옛 목록으로 덮어쓰지 않고 실패로 둔다 */
async function saveRunMerged(deps: IAcctDeps, run: IAcctRun): Promise<void> {
  const snap: IAcctRun = JSON.parse(JSON.stringify(run));
  await changeHistory(deps, (latest) => mergeRun(latest, snap));
}

/**
 * 기록 파일 바꾸기: 최신 기록을 읽어 change로 바꾼 목록을 저장한다. updateHistory가 있으면 판(ETag)을 보고 써서
 * 그사이 다른 관리자가 저장했으면 다시 읽어 다시 적용한다. change 안에서 던진 오류는 그대로 나간다
 */
async function changeHistory(deps: IAcctDeps, change: (latest: IAcctRun[]) => IAcctRun[] | undefined): Promise<void> {
  const fn = (cur: IAcctHistory | undefined): IAcctHistory | undefined => {
    const next = change(runsOf(cur));
    return next ? { ...(cur || {}), runs: next } : undefined;
  };
  if (deps.updateHistory) {
    await deps.updateHistory(fn);
    return;
  }
  const next = fn(await deps.loadHistory());
  if (next) await deps.saveHistory(next);
}

/** 진행 중 확인·되돌리기 확인이 막은 것(기록 저장 실패와 구별) */
const stopError = (msg: string): Error => Object.assign(new Error(msg), { acctStop: true });
const isStop = (e: unknown): boolean => !!e && (e as { acctStop?: boolean }).acctStop === true;
const busyText = (o: IAcctRun): string => `${o.by} 선생님이 시작한 계정 정보 바꾸기가 아직 진행 중일 수 있습니다. 30분 뒤 다시 해 주세요.`;

/** 상한을 넘으면 되돌린 기록·테스트 기록 → 모두 실패한 기록 → 그래도 넘치면 가장 오래된 기록 순으로 지운다(진행 중 기록은 남김) */
export function trimRuns(list: IAcctRun[]): IAcctRun[] {
  const out = list.slice();
  const disposable = (x: IAcctRun): number =>
    (x.status === 'running' && !x.rolledBackAt) || x.rollingBack ? 3 : x.rolledBackAt || x.test ? 0 : x.items.every((i) => i.result === 'fail') ? 1 : 2;
  for (let level = 0; level <= 2 && out.length > HISTORY_MAX; level++) {
    for (let i = out.length - 1; i >= 1 && out.length > HISTORY_MAX; i--) if (disposable(out[i]) === level) out.splice(i, 1);
  }
  return out;
}

/** 다른 관리자가 30분 안에 시작해 아직 '바꾸는 중'인 기록 */
export function othersRunning(list: IAcctRun[], meMail: string, now: number = Date.now()): IAcctRun | undefined {
  const me = (meMail || '').toLowerCase();
  return list.find((x) => {
    const rolling = !!x.rollingBack;
    const by = rolling ? x.rollBy || x.byMail : x.byMail;
    const at = rolling ? x.rollStartedAt || x.at : x.at;
    if (!((x.status === 'running' && !x.rolledBackAt) || rolling) || (by || '').toLowerCase() === me) return false;
    return now - Date.parse(at) < RUN_LOCK_MS;
  });
}

/** 되돌릴 것이 있는 기록인지 */
export function canRollback(r: IAcctRun): boolean {
  return !r.rolledBackAt && r.items.some((i) => i.result !== 'fail');
}

// ---------------------------------------------------------------- 실행

export interface IAcctDeps {
  /** Graph 호출(graph.call과 같은 모양) */
  call: <T>(method: string, path: string, body?: unknown, headers?: Record<string, string>, scopes?: string[]) => Promise<T>;
  loadHistory: () => Promise<IAcctHistory | undefined>;
  saveHistory: (h: IAcctHistory) => Promise<void>;
  /** 기록 파일을 판(ETag)을 보고 바꾸기(store.updateJson). 있으면 모든 저장이 이것을 쓴다. 없으면(시험) 읽고-쓰기 */
  updateHistory?: (mutate: (cur: IAcctHistory | undefined) => IAcctHistory | undefined) => Promise<unknown>;
  me: { id: string; name: string; mail: string };
  test: boolean;
  now?: () => Date;
  sleep?: (ms: number) => Promise<void>;
  onProgress?: (done: number, total: number) => void;
}

const wait = (deps: IAcctDeps, ms: number): Promise<void> => (deps.sleep ? deps.sleep(ms) : new Promise((resolve) => setTimeout(resolve, ms)));
const nowIso = (deps: IAcctDeps): string => (deps.now ? deps.now() : new Date()).toISOString();

/** PATCH 실패를 선생님이 알아들을 말로 */
export function patchError(e: unknown, othersOk?: boolean): string {
  const err = e as { status?: number; code?: string; message?: string };
  const msg = (err && err.message) || '';
  if (err && err.status === 403) {
    if (othersOk) return '이 계정은 관리자 역할이 있어 전역 관리자만 바꿀 수 있습니다. 전역 관리자 계정으로 이 분만 다시 해 주세요.';
    return '바꿀 권한이 없습니다. 로그인한 계정에 Microsoft 365 사용자 관리자(또는 전역 관리자) 역할이 있는지 확인해 주세요. 관리자 역할이 있는 계정은 전역 관리자만 바꿀 수 있습니다.';
  }
  if (err && (err.status === 401 || /interaction_required|login_required|no_account|token_renewal|monitor_window_timeout/i.test(msg))) {
    return '로그인이 만료되어 바꾸지 못했습니다. 앱을 닫았다 다시 연 뒤 같은 엑셀을 다시 올려 바꾸면 남은 분만 바뀝니다.';
  }
  if (err && err.status === 404) return '계정을 찾지 못했습니다(그사이 지워졌을 수 있음).';
  if (err && err.status === 400) {
    if (/onPremises|synchroniz/i.test(msg)) return '학교 서버(Active Directory)에서 받아 오는 계정이라 바꿀 수 없습니다.';
    return `Microsoft 365가 값을 받지 않았습니다. 글자 수나 모양을 확인해 주세요.${/[가-힣]/.test(msg) ? ` (${msg})` : ''}`;
  }
  return friendlyError(e);
}

/** 권한 동의 실패(동의 창 닫음·관리자 아님)를 알아들을 말로 */
export function consentError(e: unknown): string {
  const raw = String((e as { message?: string; errorCode?: string })?.message || (e as { errorCode?: string })?.errorCode || e || '');
  if (/user_cancelled|cancel/i.test(raw))
    return "권한 동의 창을 닫아 진행하지 않았습니다. 다시 눌러 동의해 주세요. 창에 '관리자 승인 필요'가 나왔다면 전역 관리자가 먼저 한 번 동의해야 합니다.";
  if (/popup_window_error|popup.*block|empty_window|interaction_in_progress/i.test(raw))
    return '권한 동의 창이 뜨지 않았습니다. 브라우저의 팝업 차단을 풀고 다시 눌러 주세요. Teams 안에서 계속 안 되면 PC 브라우저에서 앱을 열어 한 번 동의해 주세요.';
  if (/AADSTS65001|consent_required|AADSTS90094|AADSTS90008|admin_consent|need admin approval/i.test(raw)) {
    return "Microsoft 365 사용자 정보를 바꾸려면 처음 한 번 관리자 동의가 필요합니다. 전역 관리자 계정으로 다시 눌러, 뜨는 창에서 '조직을 대신하여 동의'에 체크하고 수락해 주세요. Teams 안에서 창이 뜨지 않으면 PC 브라우저에서 앱을 열어 한 번 동의하면 됩니다.";
  }
  return `권한을 받지 못했습니다. ${friendlyError(e)}`;
}

/** 모든 학교 계정의 지금 값(관리자(매니저)까지. 관리자를 못 읽으면 manager는 undefined로 둔다) */
export async function loadAcctUsers(call: IAcctDeps['call'], withManager: boolean = true): Promise<IAcctUser[]> {
  const out: IAcctUser[] = [];
  let next: string | undefined = `/users?$select=${USER_SELECT}&$top=999`;
  for (let i = 0; next && i < 50; i++) {
    const page: { value: IAcctUser[]; '@odata.nextLink'?: string } = await call('GET', next);
    out.push(...(page.value || []));
    next = page['@odata.nextLink'];
  }
  if (withManager) await loadManagers(call, out);
  return out;
}

/**
 * 관리자(매니저)를 한꺼번에 읽어 users에 붙인다(없으면 null). 실패하면 그대로(undefined = 모름) 두고 false.
 * $expand와 함께면 한 쪽이 100명까지라 쪽을 넘긴다.
 */
export async function loadManagers<U extends { id: string; manager?: IAcctManager | null }>(call: IAcctDeps['call'], users: U[]): Promise<boolean> {
  const got: { [id: string]: IAcctManager | null } = {};
  try {
    let next: string | undefined = `/users?$select=id&${MANAGER_EXPAND}&$top=100`;
    for (let i = 0; next && i < 300; i++) {
      const page: { value: { id: string; manager?: IAcctManager | null }[]; '@odata.nextLink'?: string } = await call('GET', next);
      (page.value || []).forEach((v) => (got[v.id] = v.manager && v.manager.id ? v.manager : null));
      next = page['@odata.nextLink'];
    }
    if (next) return false;
  } catch {
    return false;
  }
  users.forEach((u) => {
    if (u.id in got) u.manager = got[u.id];
  });
  return true;
}

/** 관리자(매니저) 바꾸기: 메일이 있으면 그 계정으로 정하고, ''이면 지운다(이미 없으면 그대로) */
export async function setManager(call: IAcctDeps['call'], userId: string, mail: string, ids: { [mail: string]: string } | undefined, scopes?: string[]): Promise<void> {
  const path = `/users/${encodeURIComponent(userId)}/manager/$ref`;
  if (mail) {
    const id = ids && ids[mail];
    if (!id) throw new Error(`관리자(매니저) ${mail} 계정을 찾지 못했습니다.`);
    await call('PUT', path, { '@odata.id': `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(id)}` }, undefined, scopes);
    return;
  }
  try {
    await call('DELETE', path, undefined, undefined, scopes);
  } catch (e) {
    if ((e as { status?: number }).status !== 404) throw e;
  }
}

/** 관리자 칸을 뺀 값(PATCH로 바꾸는 칸만) */
const withoutManager = (a: Partial<AcctValues>): Partial<AcctValues> => {
  const o = { ...a };
  delete o.manager;
  return o;
};

/** 쓰기 권한 토큰은 조용히만 받는다(바꾸는 도중 동의·로그인 창이 여러 개 뜨지 않게). 동의는 ensureWriteScope에서 */
const WRITE = silentScopes([USER_WRITE_SCOPE]);
const ACCESS_WRITE = silentScopes(ACCESS_SCOPES);

/**
 * 권한(User.ReadWrite.All) 받기: 처음이면 동의 창이 뜬다.
 * 이어서 내 계정에 '값이 같은' 바꾸기를 한 번 보내 Microsoft 365 사용자 관리자 역할이 있는지 확인한다(아무것도 바뀌지 않음).
 */
export async function ensureWriteScope(call: IAcctDeps['call'], withAccess?: boolean): Promise<void> {
  let me: IAcctUser;
  try {
    me = await call<IAcctUser>('GET', `/me?$select=${USER_SELECT}`, undefined, undefined, withAccess ? ACCESS_SCOPES : [USER_WRITE_SCOPE]);
  } catch (e) {
    const st = (e as { status?: number }).status;
    if (typeof st === 'number' && st > 0 && st !== 401 && st !== 403) throw new Error(friendlyError(e));
    throw new Error(consentError(e));
  }
  if (!me || !me.id || me.onPremisesSyncEnabled) return;
  try {
    await call('PATCH', `/users/${encodeURIComponent(me.id)}`, { department: me.department || null }, undefined, WRITE);
  } catch (e) {
    if ((e as { status?: number }).status === 403) {
      throw new Error(
        '로그인한 계정에 Microsoft 365 사용자 정보를 바꿀 역할이 없거나 권한 동의가 아직 안 되었습니다. Microsoft 365 관리 센터 › 역할에서 이 계정에 사용자 관리자(또는 전역 관리자) 역할을 주고(PIM을 쓰면 역할 활성화), 앱에서 로그아웃했다가 다시 로그인한 뒤 해 주세요(역할을 방금 주었다면 반영에 최대 1시간). 아무것도 바꾸지 않았습니다.'
      );
    }
    // 그 밖의 오류(일시 오류 등)는 실제 바꾸기에서 다시 드러나므로 여기서는 넘어간다
  }
}

async function readUser(deps: IAcctDeps, id: string): Promise<IAcctUser | undefined> {
  try {
    const u = await deps.call<IAcctUser>('GET', `/users/${encodeURIComponent(id)}?$select=${USER_SELECT}&${MANAGER_EXPAND}`);
    if (u && u.manager === undefined) u.manager = null;
    return u;
  } catch {
    return undefined;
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

const isMe = (deps: IAcctDeps, id: string): boolean => id === deps.me.id;

/** 바뀐 값이 실제로 들어갔는지 다시 읽어 확인(Microsoft 365가 늦게 반영할 수 있어 두 번까지 기다림) */
async function verify(deps: IAcctDeps, items: IAcctItem[], want: (i: IAcctItem) => Partial<AcctValues>): Promise<IAcctItem[]> {
  let left = items;
  for (let attempt = 0; attempt < 3 && left.length; attempt++) {
    if (attempt) await wait(deps, 2000 * attempt);
    const still: IAcctItem[] = [];
    await pool(left, 4, async (it) => {
      const u = await readUser(deps, it.userId);
      const now = u ? valuesOf(u) : undefined;
      const w = want(it);
      if (!now || (Object.keys(w) as AcctField[]).some((f) => now[f] !== w[f])) still.push(it);
    });
    left = still;
  }
  return left;
}

export interface IAcctApplyResult {
  run: IAcctRun;
  ok: number;
  failed: number;
  simulated: number;
  unverified: number;
  /** 그룹·라이선스 중 일부만 됨 */
  partial: number;
  /** 연속 권한 오류로 중간에 멈춤 */
  stoppedForRights?: boolean;
}

/**
 * 바꾸기 실행. 호출 전에 ensureWriteScope로 권한을 받아 두고, 미리 본 계획을 다시 읽은 값으로 만든 계획과 비교해 둔다.
 * 1) 기록 파일에 '바꾸는 중'과 바꾸기 전 값을 먼저 저장(실패하면 아무것도 바꾸지 않음)
 * 2) 한 사람씩 PATCH(테스트 주소는 내 계정만) 3) 다시 읽어 확인 4) 끝 기록
 */
export async function applyAcctPlan(deps: IAcctDeps, changes: IAcctChange[]): Promise<IAcctApplyResult> {
  if (!changes.length) throw new Error('바꿀 것이 없습니다.');
  const hist = await deps.loadHistory();
  const runs = runsOf(hist);
  const other = othersRunning(runs, deps.me.mail, (deps.now ? deps.now() : new Date()).getTime());
  if (other) throw new Error(busyText(other));
  const run: IAcctRun = {
    at: nowIso(deps),
    by: deps.me.name,
    byMail: deps.me.mail,
    test: deps.test || undefined,
    status: 'running',
    items: changes.map((c) => ({
      userId: c.userId,
      mail: c.mail,
      name: c.displayName || c.name,
      before: c.before,
      after: c.after,
      beforePhones: c.beforePhones,
      managerIds: c.managerIds,
      access: accessEmpty(c.access) ? undefined : cloneAccess(c.access)
    }))
  };
  // 최신 기록을 다시 읽어(판을 보고) 진행 중인 다른 작업이 없을 때만 넣는다: 두 관리자가 거의 같이 시작해도 한쪽만 통과
  try {
    await changeHistory(deps, (latest) => {
      const o = othersRunning(latest, deps.me.mail, (deps.now ? deps.now() : new Date()).getTime());
      if (o && o.at !== run.at) throw stopError(busyText(o));
      return upsertRun(latest, JSON.parse(JSON.stringify(run)));
    });
  } catch (e) {
    if (isStop(e)) throw new Error((e as Error).message);
    throw new Error(`바꾸기 전 값을 기록하지 못해 아무것도 바꾸지 않았습니다. ${friendlyError(e)}`);
  }
  let done = 0;
  let rightsFails = 0;
  let stopped = false;
  const total = run.items.length;
  // 중간 저장(창을 닫아도 어디까지 했는지 남게). 한 번에 하나만, 실패해도 계속.
  // 저장할 때마다 최신 기록을 다시 읽어 이 기록만 바꿔 넣는다(그사이 다른 관리자가 남긴 기록을 지우지 않게)
  let saving: Promise<void> = Promise.resolve();
  const midSave = (): void => {
    const snap: IAcctRun = JSON.parse(JSON.stringify(run));
    saving = saving.then(() => saveRunMerged(deps, snap).catch(() => undefined));
  };
  if (deps.onProgress) deps.onProgress(0, total);
  const one = async (it: IAcctItem): Promise<void> => {
    if (stopped) {
      it.result = 'fail';
      it.error = '권한 오류가 이어져 멈췄습니다(바꾸지 않음).';
      return;
    }
    const parts: AcctResult[] = [];
    const errs: string[] = [];
    let rights = false;
    const anyOk = (): boolean => run.items.some((x) => x !== it && (x.result === 'ok' || x.result === 'partial' || x.result === 'unverified'));
    // 1) 부서·직책·내선·사무실(+ 라이선스를 주려고 정하는 사용 위치)
    const loc = it.access && it.access.usageLocation && !deps.test ? it.access.usageLocation : undefined;
    const plain = withoutManager(it.after);
    const mgr = 'manager' in it.after;
    if (Object.keys(it.after).length || loc) {
      if (deps.test && (!isMe(deps, it.userId) || !Object.keys(plain).length)) it.fieldsResult = 'simulated';
      else {
        try {
          if (Object.keys(plain).length || loc) await deps.call('PATCH', `/users/${encodeURIComponent(it.userId)}`, patchBody(plain, loc), undefined, WRITE);
          // 관리자(매니저): 테스트 주소에서는 내 계정도 바꾸지 않는다. 실패해도 위 칸은 바뀐 것으로(되돌리기에 남게)
          if (mgr && !deps.test) {
            try {
              await setManager(deps.call, it.userId, it.after.manager as string, it.managerIds, WRITE);
              it.managerResult = 'ok';
            } catch (e) {
              it.managerResult = 'fail';
              if (!Object.keys(plain).length && !loc) throw Object.assign(new Error(`관리자(매니저)를 바꾸지 못했습니다: ${patchError(e, anyOk())}`), { status: (e as { status?: number }).status });
              errs.push(`관리자(매니저)를 바꾸지 못했습니다: ${patchError(e, anyOk())}`);
              if ((e as { status?: number }).status === 403) rights = true;
              parts.push('fail');
            }
          }
          it.fieldsResult = 'ok';
        } catch (e) {
          it.fieldsResult = 'fail';
          errs.push(it.managerResult === 'fail' ? String((e as Error).message) : patchError(e, anyOk()));
          if ((e as { status?: number }).status === 403) rights = true;
        }
      }
      parts.push(it.fieldsResult);
    }
    // 2) 그룹·라이선스(테스트 주소는 내 계정도 바꾼 것처럼만)
    if (it.access) {
      // 사용 위치를 못 정했으면 라이선스 주기는 반드시 실패하니 하지 않고 까닭을 적는다
      if (loc && it.fieldsResult === 'fail' && it.access.licAdd.length) {
        it.access.licAdd.forEach((l) => {
          l.r = 'fail';
          l.err = '사용 위치(국가)를 정하지 못해 라이선스를 주지 않았습니다.';
        });
      }
      const r = await runAccess({ call: deps.call, scopes: ACCESS_WRITE, test: deps.test, student: isStudentAccount(it.mail) }, it.userId, it.access);
      const a = it.access;
      [...a.groupsAdd, ...a.groupsRemove, ...a.licAdd, ...a.licRemove].forEach((x) => {
        parts.push(x.r === 'ok' ? 'ok' : x.r === 'simulated' ? 'simulated' : 'fail');
        if (x.err && errs.indexOf(x.err) < 0) errs.push(x.err);
      });
      if (r.rights) rights = true;
    }
    // 메일 그룹만 바뀌는 분: 앱이 바꿀 것은 없고 메일 그룹은 실행 뒤 자동 실행기로(기록은 바꾼 것으로)
    if (!parts.length && it.access && ((it.access.mailAdd || []).length || (it.access.mailRemove || []).length)) parts.push(deps.test ? 'simulated' : 'ok');
    const okN = parts.filter((p) => p === 'ok').length;
    const simN = parts.filter((p) => p === 'simulated').length;
    const failN = parts.filter((p) => p === 'fail').length;
    it.result = !failN ? (okN ? 'ok' : 'simulated') : okN || simN ? 'partial' : 'fail';
    if (errs.length) it.error = errs.join(' ');
    if (rights && !okN) {
      rightsFails++;
      // 처음부터 권한 오류가 이어지면(역할 없음) 나머지는 하지 않는다
      if (rightsFails >= 3 && !anyOk()) stopped = true;
    } else if (okN) rightsFails = 0;
    done++;
    if (deps.onProgress) deps.onProgress(done, total);
    if (done % 10 === 0 && done < total) midSave();
  };
  // 라이선스를 빼는 분을 먼저 끝낸 뒤 주는 분을 한다(미리 보기도 빠지는 수를 먼저 더해 셈)
  const frees = (it: IAcctItem): boolean => !!it.access && (it.access.licRemove.length > 0 || it.access.groupsRemove.some((g) => !!g.lic));
  const takes = (it: IAcctItem): boolean => !!it.access && it.access.licAdd.length > 0;
  // ① 빼기만 하는 분 → ② 빼고 받는 분(바꿔 끼우기) → ③ 나머지
  await pool(run.items.filter((it) => frees(it) && !takes(it)), 3, one);
  await pool(run.items.filter((it) => frees(it) && takes(it)), 3, one);
  await pool(run.items.filter((it) => !frees(it)), 3, one);
  await saving;
  const patched = run.items.filter((i) => i.fieldsResult === 'ok' && Object.keys(i.after).length > 0);
  const bad = await verify(deps, patched, (i) => (deps.test || i.managerResult === 'fail' ? withoutManager(i.after) : i.after));
  bad.forEach((i) => {
    i.fieldsResult = 'unverified';
    if (i.result === 'ok') i.result = 'unverified';
    const t = '바꾼 뒤 다시 읽었을 때 아직 예전 값이었습니다. 몇 분 뒤 Microsoft 365 관리 센터에서 확인해 주세요.';
    i.error = i.error ? `${i.error} ${t}` : t;
  });
  const count = (r: AcctResult): number => run.items.filter((i) => i.result === r).length;
  run.status = count('fail') === total ? 'failed' : 'done';
  try {
    await saveRunMerged(deps, run);
  } catch {
    // 끝 기록을 못 남겨도 '바꾸는 중' 기록(바꾸기 전 값)은 남아 있어 되돌릴 수 있다
  }
  return {
    run,
    ok: count('ok'),
    failed: count('fail'),
    simulated: count('simulated'),
    unverified: count('unverified'),
    partial: count('partial'),
    stoppedForRights: stopped || undefined
  };
}

export interface IAcctRollbackResult {
  run: IAcctRun;
  ok: number;
  failed: number;
  skipped: number;
  simulated: number;
}

/**
 * 되돌리기: 기록의 사람마다 지금 값이 '바꾼 값' 그대로인 항목만 '바꾸기 전 값'으로 돌린다.
 * 그사이 누가 다시 고친 항목은 덮어쓰지 않고 건너뛴다(끝나지 않은 기록도 같은 방법으로 되돌릴 수 있음).
 */
export async function rollbackAcctRun(deps: IAcctDeps, at: string): Promise<IAcctRollbackResult> {
  const hist = await deps.loadHistory();
  const list = runsOf(hist);
  const other = othersRunning(list, deps.me.mail, (deps.now ? deps.now() : new Date()).getTime());
  if (other) throw new Error(busyText(other));
  const found = list.find((r) => r.at === at);
  if (!found) throw new Error('되돌릴 기록을 찾지 못했습니다. 앱을 닫았다 다시 열어 주세요.');
  if (found.rolledBackAt) throw new Error(`이미 ${found.rolledBackBy || ''} 선생님이 되돌린 기록입니다.`);
  const startedAt = nowIso(deps);
  let run: IAcctRun = { ...found, items: found.items.map((i) => ({ ...i })), rollingBack: true, rollStartedAt: startedAt, rollBy: deps.me.mail };
  // 되돌리기 시작 기록: 최신 기록을 다시 읽어(판을 보고) 그 기록만 '되돌리는 중'으로 바꾼다(순서는 그대로).
  // 처음 읽은 목록을 쓰면 그사이 끝난 다른 실행의 끝 상태가 사라진다
  try {
    await changeHistory(deps, (latest) => {
      const o = othersRunning(latest, deps.me.mail, (deps.now ? deps.now() : new Date()).getTime());
      if (o) throw stopError(busyText(o));
      const cur = latest.find((r) => r.at === at);
      if (!cur) throw stopError('되돌릴 기록을 찾지 못했습니다(그사이 기록이 정리되었을 수 있음). 앱을 닫았다 다시 열어 주세요.');
      if (cur.rolledBackAt) throw stopError(`이미 ${cur.rolledBackBy || ''} 선생님이 되돌린 기록입니다.`);
      run = { ...cur, items: cur.items.map((i) => ({ ...i })), rollingBack: true, rollStartedAt: startedAt, rollBy: deps.me.mail };
      return latest.map((r) => (r.at === at ? JSON.parse(JSON.stringify(run)) : r));
    });
  } catch (e) {
    if (isStop(e)) throw new Error((e as Error).message);
    throw new Error(`되돌리기 시작을 기록하지 못해 아무것도 바꾸지 않았습니다. ${friendlyError(e)}`);
  }
  const total = run.items.length;
  let done = 0;
  const touched: { [id: string]: boolean } = {};
  if (deps.onProgress) deps.onProgress(0, total);
  const undoOne = async (it: IAcctItem): Promise<void> => {
    try {
      if (it.result === 'fail') {
        it.undo = 'none';
        it.undoNote = '바꾸지 못했던 계정이라 되돌릴 것이 없습니다.';
        return;
      }
      // 앞 되돌리기에서 이미 되돌린 분은 다시 하지 않는다
      if (it.undo === 'ok') return;
      touched[it.userId] = true;
      const testish = it.result === 'simulated' || ((run.test || deps.test) && !isMe(deps, it.userId));
      // 1.86.0 전 기록은 fieldsResult가 없고 result가 부서 등의 결과
      // 끝나지 않은 기록(result 없음)은 바뀌었는지 모르니 지금 값을 보고 판단한다
      const fr = it.fieldsResult || (it.result === 'partial' ? undefined : it.result);
      const doFields = Object.keys(it.after).length > 0 && fr !== 'fail' && !(it.result === 'partial' && !it.fieldsResult);
      const notes: string[] = [];
      let fieldUndo: IAcctItem['undo'];
      let u: IAcctUser | undefined;
      const needRead = (doFields && !testish && fr !== 'simulated') || (!!it.access && !(run.test || deps.test));
      if (needRead) u = await readUser(deps, it.userId);
      if (doFields) {
        if (testish || fr === 'simulated') fieldUndo = 'simulated';
        else if (!u) {
          fieldUndo = 'fail';
          notes.push('계정을 읽지 못했습니다.');
        } else {
          const now = valuesOf(u);
          const back: Partial<AcctValues> = {};
          const changedSince: string[] = [];
          (Object.keys(it.after) as AcctField[]).forEach((f) => {
            if (now[f] === it.after[f]) {
              if (now[f] !== it.before[f]) back[f] = it.before[f];
            } else if (now[f] !== it.before[f]) changedSince.push(FIELD_LABEL[f]);
          });
          if (!Object.keys(back).length) {
            fieldUndo = changedSince.length ? 'skipped' : 'none';
            notes.push(changedSince.length ? `그사이 ${changedSince.join('·')}을(를) 누가 다시 바꿔 두었습니다(덮어쓰지 않음).` : '이미 바꾸기 전 값입니다.');
          } else {
            const body = patchBody(back);
            if ('businessPhones' in back && it.beforePhones && it.beforePhones.length > 1 && back.businessPhones === it.before.businessPhones) body.businessPhones = it.beforePhones;
            try {
              if (Object.keys(body).length) await deps.call('PATCH', `/users/${encodeURIComponent(it.userId)}`, body, undefined, WRITE);
              if ('manager' in back) await setManager(deps.call, it.userId, back.manager as string, it.managerIds, WRITE);
              fieldUndo = 'ok';
              if (changedSince.length) notes.push(`${changedSince.join('·')}은(는) 그사이 누가 다시 바꿔 두어 그대로 두었습니다.`);
            } catch (e) {
              fieldUndo = 'fail';
              notes.push(patchError(e));
            }
          }
        }
      }
      let acc = { ok: 0, fail: 0, none: 0, simulated: 0, notes: [] as string[] };
      if (it.access) {
        const sim = !!(run.test || deps.test);
        let now: { groups: string[]; user: IAcctUser } | undefined;
        if (!sim && u) {
          try {
            now = { groups: await memberGroupIds(deps.call, it.userId), user: u };
          } catch {
            now = undefined;
          }
        }
        acc = await undoAccess({ call: deps.call, scopes: ACCESS_WRITE, test: sim, student: isStudentAccount(it.mail) }, it.userId, it.access, now, sim, !it.result);
        notes.push(...acc.notes);
        if ((it.access.mailAdd || []).length || (it.access.mailRemove || []).length) notes.push('메일 그룹은 여기서 되돌리지 않습니다(메일 그룹 실행 기록에서 되돌림).');
        if (it.access.usageLocation && acc.ok) notes.push(`사용 위치(${it.access.usageLocation})는 그대로 둡니다.`);
      }
      const any = (k: string): boolean => fieldUndo === k;
      if (any('fail') || acc.fail) it.undo = 'fail';
      else if (any('skipped')) it.undo = 'skipped'; // 그룹 등은 되돌렸어도 다시 되돌릴 수 있게 남긴다
      else if (any('ok') || acc.ok) it.undo = 'ok';
      else if (any('simulated') || acc.simulated) it.undo = 'simulated';
      else {
        it.undo = 'none';
        if (!notes.length) notes.push('이미 바꾸기 전 상태입니다.');
      }
      it.undoNote = notes.length ? notes.join(' ') : undefined;
    } catch (e) {
      it.undo = 'fail';
      it.undoNote = patchError(e);
    } finally {
      done++;
      if (deps.onProgress) deps.onProgress(done, total);
    }
  };
  // 준 라이선스를 거두는 분을 먼저(자리를 비워야 뺐던 분께 다시 줄 수 있음)
  const gave = (it: IAcctItem): boolean => !!it.access && it.access.licAdd.some((l) => l.r === 'ok');
  await pool(run.items.filter(gave), 3, undoOne);
  await pool(run.items.filter((it) => !gave(it)), 3, undoOne);
  const all = (k: IAcctItem['undo']): number => run.items.filter((i) => i.undo === k).length;
  const c = (k: IAcctItem['undo']): number => run.items.filter((i) => i.undo === k && touched[i.userId]).length;
  delete run.rollingBack;
  delete run.rollStartedAt;
  delete run.rollBy;
  // 실패·건너뜀이 있으면 다시 되돌릴 수 있게 '되돌림' 표시를 하지 않는다
  // (뒤 기록을 먼저 되돌리면 건너뛴 항목이 다시 되돌릴 수 있게 됨)
  if (run.status === 'running') run.status = 'done';
  if (!all('fail') && !all('skipped')) {
    run.rolledBackAt = nowIso(deps);
    run.rolledBackBy = deps.me.name;
  }
  // 되돌리는 사이 다른 관리자가 남긴 기록을 지우지 않게 다시 읽어 이 기록만 바꾼다
  try {
    await saveRunMerged(deps, run);
  } catch {
    /* 되돌리기는 이미 끝남. 기록만 못 남김 */
  }
  return { run, ok: c('ok'), failed: c('fail'), skipped: c('skipped'), simulated: c('simulated') };
}

// ---------------------------------------------------------------- 양식

export const ACCT_HELP = [
  "한 줄에 선생님 한 분씩 적습니다. '메일'은 꼭 적어야 합니다(학교 Microsoft 365 계정 메일). 앱은 메일로 계정을 찾습니다.",
  '부서·직함·사무실 전화(내선)·사무실·성·이름(성 빼고)·표시 이름·관리자(매니저) 중 바꿀 칸만 적습니다. 빈 칸은 지금 값을 그대로 둡니다. 이름은 표시 이름 칸에서 바꿉니다(따로 이름 칸은 없음). 예전 양식의 이름·직책·내선 칸도 그대로 읽습니다.',
  "'표시 이름'은 Teams·Outlook과 이 앱의 선생님 목록에 보이는 이름입니다. 바꾸면 앱 곳곳의 선생님 이름도 바뀌니(시간표·명단의 이름과 같아야 함) 꼭 필요할 때만 바꿉니다. 표시 이름은 지울 수 없습니다.",
  "값을 지우려면 그 칸에 - (빼기 표시) 하나만 적습니다.",
  "바꾸지 않을 항목은 칸(열)을 통째로 지워도 됩니다. 메일 칸과 '처음' 칸은 지우지 않습니다.",
  '사무실 전화는 전화번호 하나만 적습니다(예: 032-000-0000 또는 123).',
  "'관리자(매니저)' 칸에는 그 선생님의 매니저(윗사람, 예: 부장님)의 학교 메일을 적습니다. Teams·Outlook 조직도에 보입니다. 앱 관리자나 Microsoft 365 관리자 역할과는 다릅니다. 매니저를 없애려면 '-' 하나만 적습니다('빈 칸은 지우기'를 골라도 빈 칸은 그대로). 자기 자신·학생·손님(게스트)·로그인이 막힌 계정은 매니저로 정할 수 없습니다.",
  "그룹·라이선스 칸에는 그 선생님이 가질 '전체 목록'을 쉼표(,)로 나눠 적습니다. 목록에 새로 적은 것은 넣고, 지금 있는데 목록에서 지운 것은 뺍니다.",
  "그룹·라이선스 칸이 비어 있으면 그대로 둡니다('빈 칸은 지우기'를 골라도 그대로). 모두 빼려면 - 하나만 적습니다.",
  "그룹·라이선스 이름은 '지금 값을 채운 양식'에 적힌 이름 그대로 적습니다. 이름이 같은 그룹이 여럿이면 그룹 메일 주소로 적습니다.",
  "'처음 그룹'·'처음 라이선스' 칸은 양식을 받을 때의 목록입니다. 고치거나 지우지 않습니다. 양식을 받은 뒤 새로 들어간 것은 빼지 않고, 그사이 빠진 것은 다시 넣지 않습니다.",
  "'처음' 칸이 없는 엑셀(빈 양식 등)은 그룹·라이선스를 넣기만 하고 빼지는 않습니다. 빼려면 '지금 값을 채운 양식'을 받아 고칩니다.",
  "여러 그룹에 한꺼번에 넣으려면 그룹 칸에 그룹 이름을 쉼표로 이어 적습니다(예: 교무부, 1학년 담임, 과학과). 여러 선생님을 한 번에 올려도 됩니다.",
  "메일 그룹(배포 목록)·메일 사용 보안 그룹은 관리 › 실행기 자동 작업에서 '바꿔도 되는 그룹'으로 고른 것만, 바꾸기가 끝난 뒤 '📬 메일 그룹 회원 바꾸기'에서 자동 실행기로 바꿉니다. 고르지 않은 메일 그룹은 앱이 바꾸지 않습니다.",
  "동적 그룹·학교 서버에서 받아 오는 그룹·관리자 역할 그룹·Teams 수업 팀, 그룹으로 받은 라이선스는 앱이 바꾸지 않습니다('참고' 칸에 보임, 앱은 참고 칸을 읽지 않음).",
  '라이선스를 빼면 메일·OneDrive를 쓰는 라이선스가 없어질 때 30일 뒤 그 자료가 지워질 수 있습니다. 미리 보기에서 꼭 확인합니다.',
  '올리면 지금 Microsoft 365 값과 비교한 미리 보기가 먼저 나옵니다. 확인을 눌러야 실제로 바뀌고, 바꾸기 전 값은 기록에 남아 되돌릴 수 있습니다.',
  "머리글(색칠된 줄)의 이름은 바꾸지 않습니다. 다른 파일에서 복사할 때는 값으로 붙여넣기 합니다."
];

/**
 * 양식 줄. 빈 양식은 그룹·라이선스 칸까지, 지금 값을 채운 양식은 access(읽은 그룹·라이선스)가 있을 때만
 * 그 칸을 넣는다(못 읽은 칸은 빼서 '빈 칸 = 그대로'로 잘못 읽히지 않게).
 */
export function acctTemplateRows(users?: IAcctUser[], access?: IAccessData, mailOk?: MailOk): string[][] {
  const withG = !users || (!!access && !access.groupError);
  const withL = !users || (!!access && !access.skuError);
  // 관리자(매니저)를 못 읽었으면 그 칸을 뺀다(빈 칸이 '관리자 없음'으로 읽히지 않게)
  const withM = !users || staffAccounts(users).every((u) => u.manager !== undefined);
  const head = ACCT_HEADERS.filter((h) => withM || h !== FIELD_LABEL.manager);
  if (withG) head.push(ACCT_ACCESS_HEADERS[0]);
  if (withL) head.push(ACCT_ACCESS_HEADERS[1]);
  if (users && (withG || withL)) head.push(ACCT_NOTE_HEADER);
  if (users && withG) head.push(ACCT_BASE_HEADERS[0]);
  if (users && withL) head.push(ACCT_BASE_HEADERS[1]);
  const rows: string[][] = [head];
  if (users) {
    const idx = access ? indexGroups(access.groups) : undefined;
    staffAccounts(users).forEach((u) => {
      const v = valuesOf(u);
      const row = [(u.mail || u.userPrincipalName || '').toLowerCase(), v.surname, v.givenName, v.displayName, v.department, v.jobTitle, v.businessPhones, v.officeLocation].concat(withM ? [v.manager] : []);
      if (access && idx && (withG || withL)) {
        const c = accessCells(u, withG ? access : { ...access, memberOf: {} }, idx, mailOk);
        if (withG) row.push(c.groups);
        if (withL) row.push(c.licenses);
        // 못 읽은 쪽 참고는 넣지 않는다
        row.push(
          c.note
            .split(' / ')
            .filter((n) => (withG || !/^바꿀 수 없는 그룹/.test(n)) && (withL || !/^그룹으로 받은 라이선스/.test(n)))
            .join(' / ')
        );
        if (withG) row.push(c.groups);
        if (withL) row.push(c.licenses);
      }
      rows.push(row);
    });
  }
  return rows;
}

/** 교직원 계정만(학생·사용 중지·학교 서버 동기화 계정 빼고), 이름순 */
export function staffAccounts(users: IAcctUser[]): IAcctUser[] {
  return users
    .filter((u) => !isStudentAccount(u.userPrincipalName) && u.accountEnabled !== false && !u.onPremisesSyncEnabled && !/#EXT#/i.test(u.userPrincipalName))
    .sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko'));
}

export const acctTemplateName = (filled: boolean): string => (filled ? '선생님 계정 정보(지금 값).xlsx' : '선생님 계정 정보 양식.xlsx');

/** 양식 엑셀(빈 양식 또는 지금 값을 채운 양식). 모든 칸 글자 서식(내선 앞 0 보존) */
export async function buildAcctTemplate(users?: IAcctUser[], access?: IAccessData, mailOk?: MailOk): Promise<ArrayBuffer> {
  return writeTemplate(
    [{ name: ACCT_SHEET, rows: acctTemplateRows(users, access, mailOk), headRow: 1 }],
    false,
    users ? '선생님 계정 정보(지금 Microsoft 365 값)' : '선생님 계정 정보 양식',
    ACCT_HELP,
    "다 적었으면 ⚙️ 관리 › 새 학년도·학생 자료 › 선생님 계정 정보에 올립니다. 이 '작성 방법' 시트는 지우지 않아도 됩니다."
  );
}
