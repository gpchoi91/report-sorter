import { IHomeroom } from './classify';
import {
  IAppConfig,
  IAppData,
  classChangeManagerDenied,
  classChangeManagerPending,
  classChangeManagers,
  firstDenial,
  isAdmin,
  isClassChangeManager,
  managerWho,
  myClasses
} from './config';
import { DUTY_KINDS, dutyManagers, isDutyManager } from './duty';
import { dutyManagerDenied, dutyManagerPending } from './dutyPoolSync';
import { ACCOUNTS_FAILED_MSG, ACCOUNTS_LOADING_MSG, ACCOUNTS_LOADING, IAccount, IMyName, ISchoolAccounts, accountsReady, denyMessage, managerDenyMsg, nameBase, permissionCheck } from './names';

/**
 * 권한 판정 한곳(처음 화면 타일·담임 반·담당자 안내). 학교 계정 목록(school)은 앱 시작 때 한 번 읽은 것을
 * 처음 화면·기능 화면이 같게 쓴다(화면마다 판정이 달라지지 않게, I1·I2·C2).
 */

/** 학교 계정 목록 읽기 시간 제한(넘으면 읽기 실패로 보고 앱이 아는 자료로 판정, 4회차 I1·C4) */
export const ACCOUNTS_TIMEOUT_MS = 20000;

/**
 * 학교 계정 목록 읽기(앱 시작 때 한 번). 성공 → ready, 거부·빈 목록·예외·시간 초과 → failed.
 * 어떤 경우에도 'loading'으로 끝나지 않는다(영영 '확인 중'에 머물지 않게, 4회차 I1·I3·C4)
 */
export function readSchoolAccounts(load: () => Promise<IAccount[] | undefined>, timeoutMs: number = ACCOUNTS_TIMEOUT_MS): Promise<ISchoolAccounts> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  const timeout = new Promise<IAccount[] | undefined>((_resolve, reject) => {
    timer = setTimeout(() => reject(new Error('timeout')), timeoutMs);
  });
  const stop = (): void => {
    if (timer !== undefined) clearTimeout(timer);
  };
  return Promise.race([Promise.resolve().then(load), timeout]).then(
    (list) => {
      stop();
      return accountsReady(list);
    },
    () => {
      stop();
      return accountsReady(undefined);
    }
  );
}

/**
 * 처음 화면 밖(Provider 없음)에서 화면이 직접 읽은 계정 목록의 상태: 읽는 중 → loading, 읽기 실패 → failed(영영 loading 아님, 4회차 I5)
 */
export function localAccounts(teachers: IAccount[] | undefined, failed: boolean): ISchoolAccounts {
  if (teachers === undefined) return failed ? accountsReady(undefined) : ACCOUNTS_LOADING;
  return accountsReady(teachers);
}

/**
 * 담당자 확인(계정 목록 읽기)이 끝났을 때 처음 탭으로 옮길지(한 번만, 4회차 I2).
 * waited = 처음 열 때 확인 중이었음, touched = 사용자가 탭을 눌렀음. 옮길 탭(없으면 undefined)
 */
export function tabAfterCheck(o: { waited: boolean; pending: boolean; touched: boolean; tab: string; first: string }): string | undefined {
  return o.waited && !o.pending && !o.touched && o.first !== o.tab ? o.first : undefined;
}

/** 이메일 없는 담임 줄 가운데 판정 못 한 줄과 그 까닭별 안내(한 줄에 조치 하나, C8) */
export function homeroomNotes(homerooms: IHomeroom[], who: IMyName, mine: IHomeroom[]): { pending: IHomeroom[]; denied: IHomeroom[]; notes: string[] } {
  const isMine = (h: IHomeroom): boolean => mine.some((c) => c.grade === h.grade && c.cls === h.cls);
  const pending: IHomeroom[] = [];
  const denied: IHomeroom[] = [];
  const by: { [msg: string]: IHomeroom[] } = {};
  for (const h of homerooms) {
    if ((h.teacherEmail || '').trim() || isMine(h)) continue;
    const c = permissionCheck(h.teacherName, who);
    if (c.ok || !c.why || c.why === 'other') continue;
    if (c.why === 'loading') {
      pending.push(h);
      continue;
    }
    denied.push(h);
    const m = denyMessage(c, h.teacherName, 'homeroom');
    (by[m] = by[m] || []).push(h);
  }
  const notes = Object.keys(by).map((m) => `${by[m].map((h) => `${h.grade}학년 ${h.cls}반(${h.teacherName})`).join(', ')}: ${m}`);
  if (pending.length) notes.unshift(ACCOUNTS_LOADING_MSG);
  return { pending, denied, notes };
}

export interface IHomeAccess {
  /** 권한 판정용 나(학교 계정 목록 포함) */
  who: IMyName;
  admin: boolean;
  classChange: boolean;
  duty: boolean;
  /** 계정 목록을 읽는 중이라 아직 판정하지 않은 담당자 기능(타일 '확인 중') */
  pending: { classChange: boolean; duty: boolean };
  /** 같은 이름 등으로 판정하지 못해 맨 위 안내(notes)에 이미 적은 담당자 기능(열 수 없다는 안내를 또 띄우지 않게, 4회차 D 낮음) */
  denied: { classChange: boolean; duty: boolean };
  myClasses: IHomeroom[];
  /** 처음 화면 맨 위 안내(권한) */
  notes: string[];
}

/** 처음 화면 판정(타일 상태·담임 반·맨 위 안내). 기능 안 판정과 같은 학교 계정 목록을 쓴다 */
export function homeAccess(cfg: IAppConfig, data: IAppData, myName: string, school?: ISchoolAccounts): IHomeAccess {
  const who = managerWho(data, school ? { school } : {})!;
  const admin = isAdmin(cfg, data);
  const classChange = isClassChangeManager(cfg, data, myName, who);
  const duty = isDutyManager(cfg, data, myName, undefined, who);
  const pending = {
    classChange: !admin && classChangeManagerPending(cfg, data, myName, who),
    duty: !admin && dutyManagerPending(cfg, data, myName, who)
  };
  const mine = myClasses(data.homerooms, data.me, undefined, who);
  const notes: string[] = [];
  const denied = { classChange: false, duty: false };
  if (!admin) {
    const lists: string[] = [];
    const names: string[] = [];
    if (!classChange && classChangeManagerDenied(cfg, data, myName, who)) {
      denied.classChange = true;
      lists.push('수업 변경');
      classChangeManagers(cfg, data.settings).forEach((p) => !(p.email || '').trim() && names.push(p.name));
    }
    if (!duty && dutyManagerDenied(cfg, data, myName, who)) {
      denied.duty = true;
      lists.unshift('지도 당번');
      DUTY_KINDS.forEach((k) => dutyManagers(data.settings, k.key).forEach((p) => !(p.email || '').trim() && names.push(p.name)));
    }
    if (lists.length) {
      const d = firstDenial(names, who);
      notes.push(d && d.check.why !== 'homonym' ? denyMessage(d.check, d.name, 'manager') : managerDenyMsg(lists.join('·')));
    }
  }
  // 계정 목록을 못 읽었는데 내 이름이 이름만 적힌 항목(담당자·이메일 없는 담임 줄)에 있으면 한 줄(C2)
  if (school && school.status === 'failed') {
    const base = nameBase(who.base);
    const entries = classChangeManagers(cfg, data.settings)
      .concat(...DUTY_KINDS.map((k) => dutyManagers(data.settings, k.key)))
      .filter((p) => !(p.email || '').trim())
      .map((p) => p.name)
      .concat(data.homerooms.filter((h) => !(h.teacherEmail || '').trim()).map((h) => h.teacherName));
    if (entries.some((n) => nameBase(n) === base)) notes.push(ACCOUNTS_FAILED_MSG);
  }
  return { who, admin, classChange, duty, pending, denied, myClasses: mine, notes };
}

/**
 * 처음 화면 맨 위 같은 이름 안내 줄(C4: 오늘 한눈에 카드가 '⚠ 같은 이름'을 보이면 반드시 보이게).
 * meUnknown = 보기용 '나'를 정하지 못함, card = 카드가 알린 상태, access = 권한 안내 줄
 */
export function homeHomonymLines(i: { meUnknown: boolean; card: { unknown: boolean; shared: boolean }; access: string[]; meMsg: string; sharedMsg: string }): string[] {
  const out: string[] = [];
  if (i.meUnknown || i.card.unknown) out.push(i.meMsg);
  if (i.card.shared) out.push(i.sharedMsg);
  return out.concat(i.access);
}

/** 오늘 한눈에 카드의 같은 이름 상태(카드가 접혀 있으면 없음) */
export function cardHomonym(
  folded: boolean,
  classes: { st: string; v?: { shared?: boolean; slots: unknown[] } },
  duties: { st: string; v?: { shared?: boolean }[] }
): { unknown: boolean; shared: boolean } {
  if (folded) return { unknown: false, shared: false };
  return {
    unknown: classes.st === 'who' || duties.st === 'who',
    shared: (classes.st === 'ok' && !!classes.v && !!classes.v.shared && classes.v.slots.length > 0) || (duties.st === 'ok' && !!duties.v && duties.v.some((d) => !!d.shared))
  };
}
