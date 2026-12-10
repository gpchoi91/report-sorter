import { IHomeroom } from './classify';
import { IAccount, IHomonymLink, homonymEmail, nameBase, sameName, sharedEmails, splitNameCell } from './names';

/** 선생님 계정(teachers.ts ITeacher와 같은 모양의 필요한 칸만) */
export interface ITeacherAcct {
  id: string;
  name: string;
  email: string;
  upn?: string;
  displayName?: string;
}

export type ResolveState = 'ok' | 'shared' | 'unknown' | 'missing';

export interface IResolved<T extends ITeacherAcct> {
  state: ResolveState;
  /** 보낼 계정(shared면 같은 이름 선생님 모두) */
  list: T[];
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

/**
 * 이름(·이메일) → 학교 계정. 같은 이름 규칙(services/names.ts):
 *  - 이메일이 있으면 그 계정
 *  - 같은 이름 묶음의 괄호 이름('김영수(국어)')은 담임 명단·연결표로 정한 계정, 못 정하면 unknown
 *  - 같은 이름 묶음인데 기본 이름만 적힌 칸('김영수')은 알림이면(shared 허용) 같은 이름 선생님 모두, 개인 일(세특 요청 등)이면 unknown
 *  - 같은 이름 묶음이 아니면 이름이 한 분만 맞을 때
 */
export function resolveTeacher<T extends ITeacherAcct>(
  name: string,
  email: string | undefined,
  o: { teachers: T[]; hom: string[]; names: string[]; homerooms: Pick<IHomeroom, 'teacherName' | 'teacherEmail'>[]; links: IHomonymLink[]; allowShared: boolean }
): IResolved<T> {
  const byMail = (m: string): T | undefined => o.teachers.find((t) => lower(t.email) === lower(m) || (!!t.upn && lower(t.upn) === lower(m)));
  if (email) {
    const t = byMail(email);
    return t ? { state: 'ok', list: [t] } : { state: 'missing', list: [] };
  }
  const n = splitNameCell(name)[0] || name.trim();
  const h = homonymEmail(n, o.hom, o.homerooms, o.links);
  if (h.kind === 'email') {
    const t = byMail(h.email);
    return t ? { state: 'ok', list: [t] } : { state: 'missing', list: [] };
  }
  if (h.kind === 'unknown') {
    if (!o.allowShared || nameBase(n) !== n) return { state: 'unknown', list: [] };
    const accounts: IAccount[] = o.teachers.map((t) => ({ id: t.id, name: t.name, displayName: t.displayName, email: t.email, upn: t.upn }));
    const sh = sharedEmails(n, o.hom, o.names, o.homerooms, o.links, [], accounts);
    const list = sh.emails.map((m) => byMail(m)).filter((t): t is T => !!t);
    return list.length ? { state: 'shared', list } : { state: 'unknown', list: [] };
  }
  const same = o.teachers.filter((t) => sameName(n, t.name, o.hom));
  return same.length === 1 ? { state: 'ok', list: same } : same.length ? { state: 'unknown', list: [] } : { state: 'missing', list: [] };
}

export const RESOLVE_NOTE: { [k in ResolveState]: string } = {
  ok: '',
  shared: '⚠ 같은 이름 선생님께 함께',
  unknown: '같은 이름 선생님, 누구인지 모름',
  missing: '계정 못 찾음'
};
