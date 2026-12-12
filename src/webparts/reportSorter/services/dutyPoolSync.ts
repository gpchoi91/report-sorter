import { IAppConfig, ManagerData, managerWho } from './config';
import { DUTY_KINDS, IDutyTeacher, dutyManagers, isDutyManager } from './duty';
import { IHomonymLink, IMyName, ISchoolAccounts, deniedByHomonym, linkedName, nameBase, nameParen, waitsForAccounts } from './names';

/**
 * 당번 '선생님' 시트에 쓸 이름(C1). 계정 이름에는 괄호가 없어 같은 이름 두 분이 늘 '김영수' 두 줄이 되므로,
 * 같은 이름이면(명단에 기본 이름이 같은 계정이 둘 이상이거나 앱이 아는 같은 이름 묶음) 이메일로 괄호 이름을 찾아 쓴다:
 * 담임 명단 이메일 → 지금 '선생님' 시트(손으로 고친 괄호 이름 유지) → 관리자 연결표.
 * 못 찾으면 기본 이름 그대로 두고 unresolved에 넣는다(관리자 안내: 관리 › 같은 이름 선생님에서 연결).
 */
export function dutyPoolNames(
  list: { name: string; email: string }[],
  known: { homerooms?: { teacherName: string; teacherEmail?: string }[]; links?: IHomonymLink[]; sheet?: IDutyTeacher[]; homonyms?: string[] } = {}
): { people: IDutyTeacher[]; unresolved: string[] } {
  const byBase: { [b: string]: string[] } = {};
  for (const t of list) {
    const b = nameBase(t.name);
    const m = (t.email || '').trim().toLowerCase();
    const l = byBase[b] || (byBase[b] = []);
    if (m && l.indexOf(m) < 0) l.push(m);
  }
  const hom = known.homonyms || [];
  const unresolved: string[] = [];
  const people = list.map((t) => {
    const b = nameBase(t.name);
    if (nameParen(t.name) || !((byBase[b] || []).length > 1 || hom.indexOf(b) >= 0)) return { name: t.name, email: t.email };
    const f = linkedName(t.email, b, known.homerooms || [], known.links || [], known.sheet || []);
    if (f) return { name: f.name, email: t.email };
    if (unresolved.indexOf(`${t.name}(${t.email})`) < 0) unresolved.push(`${t.name}(${t.email})`);
    return { name: t.name, email: t.email };
  });
  return { people: people.sort((a, b) => a.name.localeCompare(b.name, 'ko')), unresolved };
}

/** 이름만 적힌 지도 담당자 항목이 같은 이름 때문에 나인지 정하지 못한 것(안내용: HOMONYM_DENY_MSG) */
export function dutyManagerDenied(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined = managerWho(data)): boolean {
  if (!who || isDutyManager(cfg, data, myName, undefined, who)) return false;
  return DUTY_KINDS.some((k) => dutyManagers(data.settings, k.key).some((p) => !(p.email || '').trim() && deniedByHomonym(p.name, who)));
}

/** 이름만 적힌 지도 담당자 항목에 내 이름이 있는데 학교 계정 목록을 읽는 중이라 아직 판정하지 않음(타일 '확인 중') */
export function dutyManagerPending(cfg: IAppConfig, data: ManagerData, myName: string, who: IMyName | undefined): boolean {
  if (!who || isDutyManager(cfg, data, myName, undefined, who)) return false;
  return DUTY_KINDS.some((k) => dutyManagers(data.settings, k.key).some((p) => !(p.email || '').trim() && waitsForAccounts(p.name, who)));
}

/** 당번 '선생님' 시트 맞추기를 이 계정이 해도 되는가(관리자·담당자, 판정은 학교 계정 목록까지 보고 엄격하게) */
export function poolSyncAllowed(cfg: IAppConfig, data: ManagerData, myName: string, school?: ISchoolAccounts): boolean {
  return isDutyManager(cfg, data, myName, undefined, managerWho(data, school ? { school } : {}));
}
