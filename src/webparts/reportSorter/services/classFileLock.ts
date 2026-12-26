import { CENTER_FOLDER, ICenterFolderDeps, ROLES_READ_FAIL_NOTE, ROLES_WAIT_NOTE, rolesNotReady } from './centerFolder';
import { IStoreLocation, updateJson } from './store';
import { IHomeroom } from './classify';
import { DETAIL_DIR, MYCLASS_DIR, yearDir } from './myClass';
import { Graph, friendlyError, isStatus } from './graph';
import { roleStatus, wasInRoleAt } from './config';
import { userIdOf } from './adminRecord';

/**
 * 파일 권한 맞추기(R1C-7·R1F-23 학생 정보 파일, R1F-16 연수증 파일).
 * centerFolder.ts의 방식(상속 끊기 → 사이트 소유자 그룹 = 모든 권한, 볼 분 = 편집)을 따르되,
 * 이미 따로 잠긴 파일도 지금 볼 분과 다르면 다시 맞춘다(담임·담당자·관리자가 바뀐 경우).
 *  - 먼저 볼 분을 모두 넣고, 넣기가 하나라도 실패하면 빼기는 하지 않는다(아무도 못 여는 일이 없게)
 *  - 사이트 소유자만 할 수 있다(웹 버전·SharePoint 권한 API). 못 하면 까닭을 돌려주고 아무것도 바꾸지 않은 것으로 본다
 * 실제 학교 사이트에서는 관리자가 앱 화면을 열 때만 돈다(시험은 가짜 sp로만).
 *  - 권한 명단을 믿을 수 있을 때만 돈다(R2F-1: 명단 옮기기 전·읽기 오류 때 기본 관리자만 남기고 다른 관리자·담당자를 빼지 않게)
 *  - 앱이 넣은 사람만 뺀다(R2C-4): 앱이 넣은 사람 id를 '관리자 기록/파일 권한 기록.json'에 남기고, 그 밖의 그룹·공유 링크·
 *    사이트 소유자가 손으로 넣은 분은 그대로 둔다. 사람 비교는 메일이 아니라 SharePoint 사용자 id로 한다(메일 ≠ UPN인 분)
 *  - 다만 모든 선생님에게 여는 사이트 단위 그룹(사이트 구성원·방문자 그룹, 모든 사용자, 이 사이트 팀의 구성원)은 늘 뺀다(R3C-2:
 *    선생님이 공유해 상속이 끊긴 파일에 부모 권한이 복사돼 남은 것. 앱이 맞춘 파일에는 원래 없음). 다른 팀(M365 그룹)은 두고 알림(R4C-10)
 *  - 권한 기록을 믿지 못하면 그 파일은 보류: 아무도 빼지 않고, 옛 기록에 있던 분이 남았으면 새 기록에 이어 가며 '정상'이 아님으로 알림(R4C-2)
 */

export { ROLES_READ_FAIL_NOTE, ROLES_WAIT_NOTE, rolesNotReady };

const lower = (s?: string): string => String(s || '').trim().toLowerCase();
const st = (e: unknown): number | undefined => (e as { status?: number })?.status;

interface IRole {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}

export interface ISpFile {
  id: string;
  name: string;
  file?: unknown;
  createdBy?: { user?: { email?: string } };
  sharepointIds?: { listId: string; listItemId: string; siteUrl: string };
}

export interface IItemRights {
  /** 이번에 상속을 끊고 잠금 */
  broke: boolean;
  /** 이미 잠겨 있었는데 권한을 고침(넣거나 뺌) */
  fixed: boolean;
  added: string[];
  removed: string[];
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람(R2C-4) */
  kept?: string[];
  /** kept 중 사람이 아닌 것(그룹·공유 링크) 수: 여러 분이 열 수 있음(R3C-2) */
  keptGroups?: number;
  /** kept 중 사람(메일): 관리자 안내에 누가 남았는지 보이려고(R5F-4) */
  keptPeople?: string[];
  /** 앞으로 앱이 맡을 사람 id(파일 권한 기록에 남김) */
  grants?: number[];
  /**
   * 보류 파일(권한 기록을 믿지 못함)에 남은 사람 중 믿지 못한 옛 기록에 있던 분: 앱이 넣었을 수 있어 이번에는 빼지 않았지만
   * 새 기록(grants)에 넣어 두어 다음에 맞출 때 지금 볼 분이 아니면 빠진다(R4C-2·R4F-2). kept에는 넣지 않음
   */
  held?: string[];
}

/** 보류 파일: 아무도 빼지 않되, 믿지 못한 옛 기록의 사람 id(지금 파일에 남은 분만 새 기록으로 이어 감, R4C-2) */
export interface IHeldGrant {
  hold: number[];
  /**
   * 믿지 못한 기록에 이 파일 줄조차 없음(고친 분이 줄을 지웠을 수 있음, R6C-1): 지금 담임·관리자가 아닌 사람은 모두
   * 앱이 넣었을 수 있는 분으로 보아 이번에는 빼지 않고 알리며, 새 기록에 넣어 다음에 맞출 때 빠지게 한다
   */
  all?: boolean;
}

/** 파일마다 앱이 넣은 사람 id('목록id|항목id' → SharePoint 사용자 id) */
export interface IGrantMap {
  [item: string]: number[];
}

/** 앱이 넣은 권한 기록 읽기·쓰기. load가 undefined면 기록을 읽지 못함(아무도 빼지 않음) */
export interface IGrantStore {
  load: () => Promise<IGrantMap | undefined>;
  /** 보류 파일까지(있으면 load 대신 씀, R3C-3) */
  read?: () => Promise<IGrantRead | undefined>;
  /**
   * opts.classes: 학생 정보 파일을 이 기록으로 모두 한 번 맞췄다는 표시를 남김(R6C-1. R8C-1: 처음 맞춤이 다 끝났을 때만).
   * 다 끝나지 않았으면 opts.classYears(처음 맞춤을 마친 학년도)·classPending(그 학년도에서 아직 맞추지 못한 파일)·
   * classCleared(이번에 맞춘 파일: 남은 목록에서 뺌)로 어디까지 맞췄는지만 남긴다
   */
  save: (changes: IGrantMap, opts?: IGrantSaveOpts) => Promise<void>;
}

/** 학생 정보 파일 처음 맞춤이 어디까지 됐는지(R8C-1) */
export interface IGrantSaveOpts {
  classes?: boolean;
  classYears?: number[];
  classPending?: string[];
  classCleared?: string[];
}

export const GRANT_FILE = '파일 권한 기록.json';
const grantRel = (): string => `${CENTER_FOLDER}/${GRANT_FILE}`;
export const grantKey = (ids: { listId: string; listItemId: string }): string => `${lower(ids.listId)}|${ids.listItemId}`;

interface IGrantFile {
  v?: number;
  items?: IGrantMap;
  /** 기록을 믿지 못해 다시 시작한 뒤 아직 다시 맞추지 않은 파일(이 파일들은 사람을 빼지 않음, R3C-3) */
  hold?: string[];
  /** 보류 파일의 믿지 못한 옛 기록(다시 맞출 때 그 파일에 남은 분만 새 기록에 이어 감, R4C-2) */
  suspect?: IGrantMap;
  /** 학생 정보 파일을 이 기록으로 모두 한 번 맞췄음(그 뒤로는 줄이 없는 반 파일을 손 공유로 보지 않음, R6C-1) */
  classes?: boolean;
  /**
   * 처음 맞춤이 아직 다 끝나지 않았을 때(R8C-1): 반 파일을 처음 맞춤으로 다 맞춘 학년도.
   * 여기 없는 학년도(명단을 못 읽어 건너뜀·2월의 진행 중 학년도·오류로 멈춤)의 줄 없는 파일은 다음에도 '처음'으로 본다
   */
  classYears?: number[];
  /** classYears 학년도 중 아직 맞추지 못한 반 파일(담임 메일을 정하지 못한 반 등, R8C-1). 이 파일은 다음에도 '처음'으로 본다 */
  classPending?: string[];
}

/** 읽은 권한 기록. hold = 사람을 빼지 않을 파일(기록을 믿지 못해 다시 시작한 파일) */
export interface IGrantRead {
  items: IGrantMap;
  hold?: string[];
  /** 보류 파일마다 믿지 못한 옛 기록의 사람 id(앱이 넣었을 수 있는 분, R4C-2) */
  suspect?: IGrantMap;
  /** 기록 파일이 아직 없음(처음 맞추거나 지워짐, R6C-1) */
  absent?: boolean;
  /** 마지막으로 고친 분을 믿지 못함(R6C-1: 줄이 없는 반 파일도 보류) */
  untrusted?: boolean;
  /** 학생 정보 파일을 이 기록으로 이미 모두 맞춘 적이 있음(믿는 기록일 때만) */
  classes?: boolean;
  /** 처음 맞춤을 마친 학년도·그중 아직 맞추지 못한 파일(믿는 기록이고 classes가 없을 때만, R8C-1) */
  classYears?: number[];
  classPending?: string[];
}

const cleanGrants = (m: unknown): IGrantMap => {
  const out: IGrantMap = {};
  if (!m || typeof m !== 'object' || Array.isArray(m)) return out;
  Object.keys(m as object).forEach((k) => {
    const v = (m as { [k: string]: unknown })[k];
    if (Array.isArray(v) && k.indexOf('|') > 0 && ['__proto__', 'constructor', 'prototype'].indexOf(k) < 0) out[k] = v.filter((x): x is number => typeof x === 'number' && isFinite(x));
  });
  return out;
};

const cleanHold = (v: unknown): string[] => (Array.isArray(v) ? v.filter((x): x is string => typeof x === 'string' && x.indexOf('|') > 0) : []);
const cleanYears = (v: unknown): number[] => (Array.isArray(v) ? v.filter((x): x is number => typeof x === 'number' && x >= 2000 && x <= 2200 && Math.floor(x) === x) : []);
const uniq = <T>(a: T[]): T[] => Array.from(new Set(a));

/**
 * 기록을 쓴 분을 믿는가: 지금 관리자·간편 관리센터 담당자·기본 관리자, 또는 기록을 고친 그때 권한 명단의 관리자(R3C-3·R3F-13).
 * id = 고친 분의 사용자 id(lastModifiedBy.user.id): 메일이 명단과 달라도(메일 ≠ UPN) 사용자 id로 견줄 수 있게(R4C-2)
 */
export type GrantWriterCheck = (mail: string, at?: string, id?: string) => boolean | Promise<boolean>;

/**
 * '00. 앱 설정/관리자 기록/파일 권한 기록.json'(관리자·간편 관리센터 담당자만 편집하게 잠기는 폴더).
 * 마지막으로 고친 분을 믿을 수 없으면(writers) 기록의 사람 목록은 쓰지 않고, 그 기록에 있던 파일은 모두 '보류'로 둔다:
 * 이번에는 그 파일에서 아무도 빼지 않고(앱이 넣은 분인지 모름), 다시 맞춘 파일부터 새 기록을 쓴다(R3C-3).
 * 읽기 오류면 undefined(이번에는 아무도 빼지 않음).
 */
export function grantStore(graph: Pick<Graph, 'call'>, loc: IStoreLocation, writers: string[] | GrantWriterCheck): IGrantStore {
  const list = Array.isArray(writers) ? writers.map(lower).filter((x) => /@/.test(x)) : [];
  // 쓴 분 확인은 메일이 먼저, 안 맞으면 사용자 id로(명단 메일 → 사용자 id, R4C-2)
  const byId = async (id: string): Promise<boolean> => {
    if (!id) return false;
    const ids = await Promise.all(list.map((m) => userIdOf(graph, m)));
    return ids.some((x) => !!x && x === id);
  };
  const trusted: GrantWriterCheck = Array.isArray(writers) ? (m, _at, id) => list.indexOf(lower(m)) >= 0 || byId(lower(id)) : writers;
  const path = (): string => {
    const f = `${encodeURIComponent(CENTER_FOLDER)}/${encodeURIComponent(GRANT_FILE)}`;
    return loc.folderId ? `/drives/${loc.driveId}/items/${loc.folderId}:/${f}:` : `/drives/${loc.driveId}/root:/${encodeURI(loc.path || '')}/${f}:`;
  };
  // 마지막으로 읽은 기록을 믿지 못했으면 쓸 때 옛 사람 목록을 버리고 그 파일들을 보류로 남긴다
  let reset: string[] | undefined;
  let resetSuspect: IGrantMap = {};
  const read = async (id: string): Promise<IGrantFile | undefined> => {
    const buf = await graph.call<unknown>('GET', `/drives/${loc.driveId}/items/${id}/content`, undefined, undefined, undefined, true);
    const text = buf instanceof ArrayBuffer ? new TextDecoder('utf-8').decode(buf).trim() : '';
    return buf instanceof ArrayBuffer ? (text ? JSON.parse(text) : undefined) : (buf as IGrantFile);
  };
  const store: IGrantStore = {
    load: async (): Promise<IGrantMap | undefined> => {
      const r = await store.read!();
      return r && r.items;
    },
    read: async (): Promise<IGrantRead | undefined> => {
      reset = undefined;
      resetSuspect = {};
      try {
        const meta = await graph.call<{ id: string; lastModifiedDateTime?: string; lastModifiedBy?: { user?: { email?: string; id?: string } } }>(
          'GET',
          `${path()}?$select=id,lastModifiedBy,lastModifiedDateTime`
        );
        if (!meta || !meta.id) return { items: {}, absent: true };
        const u = (meta.lastModifiedBy && meta.lastModifiedBy.user) || {};
        const by = lower(u.email);
        const v = await read(meta.id);
        const hold = cleanHold(v && v.hold);
        const items = cleanGrants(v && v.items);
        const sus = cleanGrants(v && v.suspect);
        if (!(by || u.id) || !(await trusted(by, meta.lastModifiedDateTime, lower(u.id)))) {
          // 믿지 못하는 기록: 사람 목록은 버리고, 적힌 파일은 모두 보류(빼기만 막으므로 누가 고쳤든 안전한 쪽).
          // 옛 사람 목록은 '앱이 넣었을 수 있는 분'으로만 남긴다(다시 맞출 때 그 파일에 남은 분만 새 기록에 이어 감, R4C-2)
          reset = Array.from(new Set(Object.keys(items).concat(hold)));
          reset.forEach((k) => {
            const ids = Array.from(new Set((items[k] || []).concat(sus[k] || [])));
            if (ids.length) resetSuspect[k] = ids;
          });
          return { items: {}, hold: reset.slice(), suspect: { ...resetSuspect }, untrusted: true };
        }
        const suspect: IGrantMap = {};
        hold.forEach((k) => {
          if (sus[k] && sus[k].length) suspect[k] = sus[k];
        });
        const done = !!v && v.classes === true;
        const years = done ? [] : cleanYears(v && v.classYears);
        const pending = done ? [] : cleanHold(v && v.classPending);
        return {
          items,
          ...(hold.length ? { hold } : {}),
          ...(Object.keys(suspect).length ? { suspect } : {}),
          ...(done ? { classes: true } : {}),
          ...(years.length ? { classYears: years } : {}),
          ...(pending.length ? { classPending: pending } : {})
        };
      } catch (e) {
        if (isStatus(e, 404)) return { items: {}, absent: true };
        return undefined;
      }
    },
    save: async (changes: IGrantMap, opts?: IGrantSaveOpts): Promise<void> => {
      const o = opts || {};
      const progress = !!(o.classYears && o.classYears.length) || !!(o.classPending && o.classPending.length) || !!(o.classCleared && o.classCleared.length);
      if (!Object.keys(changes).length && !o.classes && !progress) return;
      const done = Object.keys(changes);
      await updateJson<IGrantFile>(graph as Graph, loc, grantRel(), (cur) => {
        const hold = (reset ? reset : cleanHold(cur && cur.hold)).filter((k) => done.indexOf(k) < 0);
        const was = reset ? resetSuspect : cleanGrants(cur && cur.suspect);
        const suspect: IGrantMap = {};
        hold.forEach((k) => {
          if (was[k] && was[k].length) suspect[k] = was[k];
        });
        // 학생 정보 파일 표시(R6C-1): 이번에 맞췄거나, 이미 있었거나, 믿지 못한 기록을 다시 시작한 경우(누가 줄을 지웠을 수 있어
        // 그 뒤로 줄이 없는 반 파일을 '처음'으로 보아 손 공유로 굳히지 않게)
        const classes = !!o.classes || !!reset || (!!cur && cur.classes === true);
        // 처음 맞춤이 어디까지 됐는지(R8C-1): 다 끝났으면 표시만, 아니면 마친 학년도·남은 파일을 이어 씀(여러 기기가 같이 써도 합침)
        const cleared = o.classCleared || [];
        const years = classes ? [] : uniq(cleanYears(cur && cur.classYears).concat(o.classYears || [])).sort((a, b) => a - b);
        const pending = classes ? [] : uniq(cleanHold(cur && cur.classPending).concat(o.classPending || [])).filter((k) => cleared.indexOf(k) < 0);
        return {
          v: 1,
          items: { ...(reset ? {} : cleanGrants(cur && cur.items)), ...changes },
          ...(hold.length ? { hold } : {}),
          ...(Object.keys(suspect).length ? { suspect } : {}),
          ...(classes ? { classes: true } : {}),
          ...(years.length ? { classYears: years } : {}),
          ...(pending.length ? { classPending: pending } : {})
        };
      });
    }
  };
  return store;
}

/**
 * 앱 권한 기록. 믿는 쓴 분 = 지금 믿는 명단의 관리자·간편 관리센터 담당자·기본 관리자, 또는 기록을 고친 그때 관리자였던 분
 * (관리자가 바뀌어도 기록이 날아가지 않게, R3C-3). 연수·지도 등 다른 담당자는 믿지 않는다(남의 권한을 '앱이 준 것'으로 적지 못하게, R3F-13)
 */
export function appGrantStore(graph: Pick<Graph, 'call'>, loc: IStoreLocation): IGrantStore {
  const st = roleStatus();
  const now = (st.roles.admins || [])
    .concat((st.roles.m365 && st.roles.m365.managers) || [])
    .concat(st.origin)
    .map((p) => lower(p && p.email))
    .filter((m) => /@/.test(m));
  return grantStore(graph, loc, async (mail, at, id) => {
    if (mail && (now.indexOf(lower(mail)) >= 0 || (!!at && (wasInRoleAt(['admins'], mail, at) === true || wasInRoleAt(['m365', 'managers'], mail, at) === true)))) return true;
    // 메일이 명단과 다른 분(메일 ≠ UPN): 지금 믿는 분들의 사용자 id와 견준다(R4C-2. 못 찾으면 믿지 않음)
    if (!id) return false;
    const ids = await Promise.all(now.map((m) => userIdOf(graph, m)));
    return ids.some((x) => !!x && x === lower(id));
  });
}

/** 사이트에서 한 번 읽는 값(소유자 그룹·권한 종류)과 사람 id 캐시 */
export interface ISiteCtx {
  siteUrl: string;
  ownerId: number;
  fullId: number;
  editId: number;
  /** 모든 선생님에게 여는 사이트 그룹(구성원·방문자 그룹) id(R3C-2) */
  wideIds?: number[];
  /** 이 사이트에 붙은 팀(Microsoft 365 그룹) id(소문자). 그 팀 구성원 클레임만 모든 선생님 그룹으로 봄(R4C-10) */
  teamGroup?: string;
  ids: { [mail: string]: number };
}

export async function siteCtx(d: ICenterFolderDeps, siteUrl: string): Promise<ISiteCtx> {
  const owner = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/associatedownergroup?$select=Id');
  const full = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(5)?$select=Id');
  const edit = await d.sp<{ Id: number }>(siteUrl, 'GET', 'web/roledefinitions/getbytype(3)?$select=Id');
  // 구성원·방문자 그룹이 없는 사이트도 있다(없으면 이름 규칙으로만 찾음)
  const idOf = (p: string): Promise<number | undefined> =>
    d.sp<{ Id?: number }>(siteUrl, 'GET', p).then(
      (g) => (g && typeof g.Id === 'number' ? g.Id : undefined),
      () => undefined
    );
  const wideIds = [await idOf('web/associatedmembergroup?$select=Id'), await idOf('web/associatedvisitorgroup?$select=Id')].filter((x): x is number => x !== undefined && x !== owner.Id);
  // 사이트에 붙은 팀 id(팀에 붙지 않은 사이트는 0으로만 된 id). 못 읽으면 어떤 M365 그룹도 빼지 않음(남은 그룹으로 알림)
  const gid = await d.sp<{ GroupId?: string }>(siteUrl, 'GET', 'site?$select=GroupId').then(
    (x) => lower(x && x.GroupId),
    () => ''
  );
  const teamGroup = /^[0-9a-f-]{36}$/.test(gid) && /[1-9a-f]/.test(gid) ? gid : undefined;
  return { siteUrl, ownerId: owner.Id, fullId: full.Id, editId: edit.Id, wideIds, ...(teamGroup ? { teamGroup } : {}), ids: {} };
}

/**
 * 모든 선생님(또는 조직 전체)에게 여는 그룹인가(R3C-2): 사이트 구성원·방문자 그룹, '모든 사람'·'외부 사용자를 제외한 모든 사람',
 * 이 사이트에 붙은 팀(Microsoft 365 그룹)의 구성원. 공유 링크·다른 팀(다른 M365 그룹)·다른 그룹·사람은 아님(그대로 두고 알림, R4C-10)
 */
export function isWideGroup(c: Pick<ISiteCtx, 'wideIds' | 'teamGroup'>, r: { PrincipalId: number; Member?: { PrincipalType?: number; LoginName?: string } }): boolean {
  if ((c.wideIds || []).indexOf(r.PrincipalId) >= 0) return true;
  if (r.Member && r.Member.PrincipalType === 1) return false;
  const login = lower(r.Member && r.Member.LoginName);
  if (login === 'c:0(.s|true' || login.indexOf('spo-grid-all-users') >= 0) return true;
  const m = /^c:0o\.c\|federateddirectoryclaimprovider\|([0-9a-f-]+)$/.exec(login);
  return !!m && !!c.teamGroup && m[1] === lower(c.teamGroup);
}

async function principal(d: ICenterFolderDeps, c: ISiteCtx, mail: string): Promise<number> {
  // eslint-disable-next-line require-atomic-updates
  if (c.ids[mail] === undefined) c.ids[mail] = (await d.sp<{ Id: number }>(c.siteUrl, 'POST', 'web/ensureuser', { logonName: `i:0#.f|membership|${mail}` })).Id;
  return c.ids[mail];
}

const mailOf = (r: IRole): string => lower((r.Member && r.Member.Email) || String((r.Member && r.Member.LoginName) || '').split('|').pop());
const labelOf = (r: IRole): string => (r.Member && r.Member.PrincipalType === 1 ? mailOf(r) : String((r.Member && r.Member.LoginName) || r.PrincipalId));

/**
 * 파일 하나를 사이트 소유자 그룹 + want(메일)만 편집하게 맞춘다.
 * 잠기지 않은 파일: 사람 id를 먼저 구한 뒤 끊는다(중간에 멈춰도 볼 분이 못 보게 되는 일을 줄이려고).
 * 잠긴 파일: 빠진 분을 넣고, 넣기가 다 되면 앱이 전에 넣은 사람 중 지금 볼 분이 아닌 분과
 * 모든 선생님에게 여는 사이트 그룹(isWideGroup)을 뺀다(R2C-4·R3C-2). 그 밖의 그룹·공유 링크는 둔다.
 *  granted: 이 파일에 앱이 전에 넣은 사람 id. undefined = 기록 없음(앞 버전이 잠근 파일: 사람은 앱이 넣은 것으로 봄, 그룹·링크는 둠),
 *  'unreadable' = 기록을 읽지 못함(아무도 빼지 않음),
 *  { hold } = 기록을 믿지 못해 보류한 파일(아무도 빼지 않음. 옛 기록에 있던 분이 남았으면 held로 알리고 새 기록 grants에 이어 감, R4C-2).
 *  { hold, all } = 믿지 못한 기록에 이 파일 줄도 없음: 지금 볼 분이 아닌 사람은 모두 held(R6C-1)
 * 사람 비교는 SharePoint 사용자 id로(메일과 UPN이 다른 분을 넣자마자 빼지 않게). 메일이 맞으면 id를 따로 구하지 않는다.
 */
export async function syncItemRights(
  d: ICenterFolderDeps,
  c: ISiteCtx,
  ids: { listId: string; listItemId: string },
  wantIn: string[],
  granted?: number[] | 'unreadable' | IHeldGrant
): Promise<IItemRights> {
  const want = Array.from(new Set(wantIn.map(lower).filter((x) => /@/.test(x))));
  const item = `web/lists(guid'${ids.listId}')/items(${ids.listItemId})`;
  const out: IItemRights = { broke: false, fixed: false, added: [], removed: [], kept: [], grants: [] };
  const u = await d.sp<{ HasUniqueRoleAssignments?: boolean }>(c.siteUrl, 'GET', `${item}?$select=HasUniqueRoleAssignments`);
  if (!u || !u.HasUniqueRoleAssignments) {
    const pids: number[] = [];
    for (const m of want) pids.push(await principal(d, c, m));
    await d.sp(c.siteUrl, 'POST', `${item}/breakroleinheritance(copyRoleAssignments=false,clearSubscopes=true)`);
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    for (const id of pids) await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.broke = true;
    out.added = want.slice();
    out.grants = pids.slice();
    return out;
  }
  const list = await d.sp<{ value?: IRole[] }>(c.siteUrl, 'GET', `${item}/roleassignments?$expand=Member&$select=PrincipalId,Member/Email,Member/PrincipalType,Member/LoginName`);
  const now = (list && list.value) || [];
  if (!now.some((r) => r.PrincipalId === c.ownerId)) {
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${c.ownerId},roledefid=${c.fullId})`);
    out.fixed = true;
  }
  const people = now.filter((r) => r.PrincipalId !== c.ownerId && !!r.Member && r.Member.PrincipalType === 1);
  const wantIds: number[] = [];
  // 넣기 먼저(실패하면 던져서 빼기를 하지 않음)
  for (const mail of want) {
    const byMail = people.find((r) => mailOf(r) === mail);
    if (byMail) {
      wantIds.push(byMail.PrincipalId);
      continue;
    }
    const id = await principal(d, c, mail);
    wantIds.push(id);
    if (now.some((r) => r.PrincipalId === id)) continue;
    await d.sp(c.siteUrl, 'POST', `${item}/roleassignments/addroleassignment(principalid=${id},roledefid=${c.editId})`);
    out.added.push(mail);
    out.fixed = true;
  }
  out.grants = wantIds.slice();
  const heldGrant = granted && typeof granted === 'object' && !Array.isArray(granted) ? granted : undefined;
  const held = heldGrant ? heldGrant.hold : undefined;
  for (const r of now) {
    if (r.PrincipalId === c.ownerId || wantIds.indexOf(r.PrincipalId) >= 0) continue;
    const isPerson = !!r.Member && r.Member.PrincipalType === 1;
    // 모든 선생님에게 여는 사이트 그룹은 기록과 관계없이 뺀다(앱이 맞춘 파일에는 원래 없음, R3C-2)
    const mine = isWideGroup(c, r) || (granted === undefined ? isPerson : Array.isArray(granted) ? granted.indexOf(r.PrincipalId) >= 0 : false);
    if (!mine && held && isPerson && (heldGrant!.all || held.indexOf(r.PrincipalId) >= 0)) {
      // 보류 파일: 앱이 넣었을 수 있는 분은 이번에는 빼지 않고 알리며, 새 기록에 넣어 다음에 맞출 때 빠지게(R4C-2)
      (out.held = out.held || []).push(labelOf(r));
      out.grants.push(r.PrincipalId);
      continue;
    }
    if (!mine) {
      out.kept!.push(labelOf(r));
      if (!isPerson) out.keptGroups = (out.keptGroups || 0) + 1;
      else (out.keptPeople = out.keptPeople || []).push(labelOf(r));
      continue;
    }
    await d.sp(c.siteUrl, 'DELETE', `${item}/roleassignments/getbyprincipalid(${r.PrincipalId})`);
    out.removed.push(labelOf(r));
    out.fixed = true;
  }
  return out;
}

/** 폴더 안 파일(하위 폴더 빼고) 모두: id·이름·만든 분·SharePoint 위치 */
export async function listFolderFiles(d: ICenterFolderDeps, first: string): Promise<ISpFile[]> {
  const files: ISpFile[] = [];
  let next: string | undefined = first;
  while (next) {
    const page: { value?: ISpFile[]; '@odata.nextLink'?: string } = await d.call('GET', next);
    ((page && page.value) || []).forEach((x) => {
      if (x && x.file && x.sharepointIds && x.sharepointIds.siteUrl) files.push(x);
    });
    next = page && page['@odata.nextLink'];
  }
  return files;
}

// ---------------------------------------------------------------- 학생 정보 파일(반별)

export interface IClassLockResult {
  ok: boolean;
  /** 이번에 잠근 파일 수 */
  locked: number;
  /** 이미 잠겨 있었는데 볼 분을 다시 맞춘 파일 수(담임이 바뀐 경우 등) */
  fixed: number;
  /** 손댈 것이 없던 파일 수 */
  same: number;
  /** 담임 메일을 정하지 못해 건드리지 않은 반('1-2') */
  skipped: string[];
  /** 반을 알 수 없는 파일 이름(관리자만 보게 잠금) */
  unknown: string[];
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람이 있는 파일 수(R2C-4) */
  foreign?: number;
  /** 그중 그룹·공유 링크가 남은 파일 수(여러 분이 열 수 있어 '정상'으로 보이지 않음, R3C-2) */
  foreignGroups?: number;
  /** 권한 기록을 믿지 못해 이번에 빼지 않은, 앱이 넣었을 수 있는 분(메일, 겹침 없이). 있으면 '정상'으로 보이지 않음(R4C-2) */
  held?: string[];
  /** 그분들이 남은 파일 수 */
  heldFiles?: number;
  /** 앱이 넣지 않아(기록 없이 손으로 공유) 그대로 둔 사람(메일, 겹침 없이, R5F-4) */
  keptPeople?: string[];
  /** 반 파일마다('1-2', 지난·다음 학년도는 '2025학년도 1-2') 그대로 둔 사람(R6F-3: 누가 어느 반 파일에 남았는지) */
  keptBy?: { [file: string]: string[] };
  /** 반 파일마다 보류로 남은 분(R6F-3) */
  heldBy?: { [file: string]: string[] };
  /**
   * 파일 권한 기록이 아직 없어(처음 맞춤, 또는 기록 파일이 지워짐) 기록 줄이 없는 파일의 사람을 손으로 공유한 분으로 보고 둔 경우(R6C-1).
   * 옛 담임 등 앱이 넣었던 분일 수도 있어 결과를 '정상'으로 보이지 않는다
   */
  firstKept?: boolean;
  /** firstKept인데 파일 권한 기록 파일 자체가 없었음(처음이거나 지워짐). 아니면 기록은 있는데 학생 정보 파일 표시만 없었음(R8U-4) */
  firstAbsent?: boolean;
  /** 파일 권한 기록을 저장하지 못함(R6C-1: 다음에 담임이 바뀌어도 옛 담임이 빠지지 않을 수 있음) */
  saveFailed?: boolean;
  /** 권한을 맞춘 학년도(R2F-5) */
  years?: number[];
  /** 담임 명단을 쓸 수 없어 건드리지 않은 학년도(R2C-3) */
  waitYears?: number[];
  /** waitYears의 까닭이 명단이 지난 학년도 것이라서('sure')이거나 그럴 수 있어서('maybe')면 적음(R2F-2) */
  oldRoster?: 'sure' | 'maybe';
  /** 권한 명단을 믿을 수 없어 아무것도 하지 않음(R2F-1) */
  waiting?: boolean;
  error?: string;
}

/** '학생 상세 1-2.xlsx' → 1학년 2반 */
export function classOfDetailFile(name: string): { grade: number; cls: number } | undefined {
  const m = /^학생 상세 (\d)-(\d{1,2})\.xlsx$/i.exec(String(name || '').trim());
  if (!m) return undefined;
  const grade = Number(m[1]);
  const cls = Number(m[2]);
  return grade >= 1 && grade <= 3 && cls >= 1 ? { grade, cls } : undefined;
}

/**
 * 반마다 볼 수 있는 담임 메일. 담임 명단에 메일이 없으면 선생님 목록에서 이름이 한 분만 맞을 때 그 메일.
 * 반에 담임 줄이 있는데 한 분이라도 메일을 정하지 못하면 undefined(그 반 파일은 건드리지 않음: 담임이 못 열게 되지 않게).
 * 담임 줄이 아예 없는 반도 undefined(R2C-3: 명단을 못 읽었거나 반이 빠진 명단으로 담임 권한을 지우지 않게)
 */
export function classViewers(homerooms: IHomeroom[], teachers: { name: string; email: string }[] | undefined, grade: number, cls: number): string[] | undefined {
  const hs = homerooms.filter((h) => h.grade === grade && h.cls === cls);
  if (!hs.length) return undefined;
  const out: string[] = [];
  for (const h of hs) {
    const mail = lower(h.teacherEmail);
    if (/@/.test(mail)) {
      out.push(mail);
      continue;
    }
    const name = String(h.teacherName || '').trim();
    const hit = name && teachers ? teachers.filter((t) => String(t.name || '').trim() === name && /@/.test(t.email || '')) : [];
    if (hit.length !== 1) return undefined;
    out.push(lower(hit[0].email));
  }
  return out;
}

export const CLASS_LOCK_FAIL = (why: string): string =>
  `학생 정보 파일(생년월일·전화·상담 기록)을 그 반 담임·관리자만 보게 맞추지 못했습니다. 그동안은 반별 학생 정보 파일을 다른 선생님도 SharePoint에서 열 수 있습니다. ${why}`.trim();

const lockWhy = (e: unknown): string => {
  const s = st(e);
  return s === 401 || s === 403
    ? '파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 ⚙️ 관리 › 새 학년도·학생 자료를 한 번 열면 맞춰집니다.'
    : `잠시 뒤 이 화면을 다시 열어 주세요. (${friendlyError(e)})`;
};

const addUniq = (a: string[] | undefined, b: string[]): string[] => Array.from(new Set((a || []).concat(b)));

/** 안내에 보일 메일 목록: 앞 5명 + '외 N명'(막대가 화면을 덮지 않게, R5U-8) */
export function shortList(list: string[], max: number = 5): string {
  return list.slice(0, max).join(', ') + (list.length > max ? ` 외 ${list.length - max}명` : '');
}

/**
 * 기록을 한 번 읽어 파일마다 넘기고, 바뀐 것만 모았다가 끝에 한 번 쓴다.
 * unrecordedManual(학생 정보 파일, R5F-4·R6C-1): 기록에 이 파일 줄이 없을 때
 *  - 이 파일을 아직 처음 맞춤으로 맞추지 않음(기록 파일이 없음, 또는 믿는 기록에 '모두 맞춤' 표시가 없고
 *    이 파일의 학년도가 '처음 맞춤을 마친 학년도'에 없거나 이 파일이 '아직 맞추지 못한 파일'에 있음, R8C-1)
 *    → 그 파일의 사람은 손으로 공유한 분으로 보고 빼지 않는다. 다만 결과를 '정상'으로 보이지 않고 반별 이름을 알린다(firstKept)
 *  - 믿지 못한 기록 → 보류(아무도 빼지 않고, 지금 볼 분이 아닌 사람은 모두 '앱이 넣었을 수 있는 분'으로 알림)
 *  - 그 밖(믿는 기록, 이미 맞춘 적 있음) → 앞 버전처럼 사람은 앱이 넣은 것으로 봄(옛 담임이 빠짐)
 * '모두 맞춤' 표시(classes)는 모든 학년도의 반 파일을 건너뛴 것 없이 다 맞췄을 때만 남긴다(R8C-1: 건너뛴 반·명단을 못 읽은
 * 학년도·2월의 진행 중 학년도·오류로 멈춘 학년도의 파일이 다음에 말없이 '처음 아님'이 되지 않게). 그 전에는 마친 학년도와
 * 남은 파일만 적는다.
 * 연수증 파일은 앞 버전이 잠갔으므로 쓰지 않음(줄이 없으면 앱이 넣은 것으로 봄)
 */
class GrantBook {
  /** 읽은 기록(undefined = 읽지 못함) */
  private map: IGrantMap | undefined;
  private hold: string[] = [];
  private loaded = false;
  private suspect: IGrantMap = {};
  /** 기록 파일이 없음(또는 load만 있는 옛 저장소): 모든 파일이 처음(R6C-1) */
  private firstAll = false;
  /** 기록 파일 자체가 없었음(R8U-4: '기록이 지워짐'은 이때만 말함) */
  public absent = false;
  /** 믿는 기록에 '모두 맞춤' 표시가 있음 */
  private classesDone = false;
  /** 앞서 처음 맞춤을 마친 학년도·그중 남은 파일(R8C-1) */
  private prevYears: number[] = [];
  private prevPending: string[] = [];
  /** 믿지 못한 기록(R6C-1) */
  private untrusted = false;
  /** 이번에 처음 맞춤을 마친 학년도·건너뛴 파일·맞춘 파일(R8C-1) */
  private doneYears: number[] = [];
  private pendAdd: string[] = [];
  private cleared: string[] = [];
  /** 이번에 본 모든 학년도(lockAllClassFiles만: 다 끝났는지 보려고) */
  private allYears: number[] | undefined;
  /** 이번에 폴더에서 본 반 파일(맞춘 것·건너뛴 것 모두). 모든 학년도를 끝까지 돈 뒤 여기에 없는 남은 파일은 지워진 것(R9C-3) */
  private seen: string[] = [];
  public changes: IGrantMap = {};
  constructor(
    private marks?: IGrantStore,
    private unrecordedManual: boolean = false
  ) {}
  private async load(): Promise<void> {
    if (this.loaded || !this.marks) return;
    this.loaded = true;
    const m = this.marks;
    if (m.read) {
      const r = await m.read().catch(() => undefined);
      this.map = r && r.items;
      this.hold = (r && r.hold) || [];
      this.suspect = (r && r.suspect) || {};
      this.untrusted = !!(r && r.untrusted);
      this.firstAll = !!r && !!r.absent;
      this.absent = !!r && !!r.absent;
      this.classesDone = !!r && !r.absent && !r.untrusted && !!r.classes;
      this.prevYears = (r && !r.untrusted && r.classYears) || [];
      this.prevPending = (r && !r.untrusted && r.classPending) || [];
    } else {
      this.map = await m.load().catch(() => undefined);
      this.firstAll = true;
    }
  }
  /** 이 파일(학년도 year)을 아직 처음 맞춤으로 맞추지 않았는가(R8C-1) */
  private firstOf(k: string, year?: number): boolean {
    if (this.untrusted) return false;
    if (this.firstAll) return true;
    if (this.classesDone) return false;
    return year === undefined || this.prevYears.indexOf(year) < 0 || this.prevPending.indexOf(k) >= 0;
  }
  public async of(ids: { listId: string; listItemId: string }, year?: number): Promise<number[] | 'unreadable' | IHeldGrant | undefined> {
    if (!this.marks) return undefined;
    await this.load();
    // 기록을 읽지 못함 → 아무도 빼지 않음. 믿지 못해 보류한 파일 → 아무도 빼지 않되 옛 기록의 분을 알림(R4C-2)
    if (!this.map) return 'unreadable';
    const k = grantKey(ids);
    this.seen.push(k);
    if (this.hold.indexOf(k) >= 0) return { hold: (this.suspect[k] || []).slice() };
    const v = this.map[k];
    if (v !== undefined || !this.unrecordedManual) return v;
    if (this.untrusted) return { hold: [], all: true };
    return this.firstOf(k, year) ? [] : undefined;
  }
  /** 이 파일을 '처음 맞춤'이라 손 공유로 보고 두었는가(of 다음에) */
  public firstFor(ids: { listId: string; listItemId: string }, year?: number): boolean {
    const k = grantKey(ids);
    return !!this.map && this.unrecordedManual && this.hold.indexOf(k) < 0 && this.map[k] === undefined && this.firstOf(k, year);
  }
  public note(ids: { listId: string; listItemId: string }, r: IItemRights): void {
    if (!this.marks || !r.grants) return;
    const k = grantKey(ids);
    this.cleared.push(k);
    const prev = this.map ? this.map[k] : undefined;
    const next = r.grants.slice().sort((a, b) => a - b);
    if (!prev || prev.length !== next.length || prev.some((x, i) => x !== next[i])) this.changes[k] = next;
  }
  /** 이 반 파일은 이번에 맞추지 않음(담임 메일을 정하지 못한 반 등): 처음 맞춤을 마친 학년도여도 다음에 '처음'으로 봄(R8C-1) */
  public skip(ids: { listId: string; listItemId: string }): void {
    this.pendAdd.push(grantKey(ids));
    this.seen.push(grantKey(ids));
  }
  /** 이 학년도의 반 파일을 끝까지 돌았음(건너뛴 파일은 skip으로 따로 남음, R8C-1) */
  public yearDone(year: number): void {
    this.doneYears.push(year);
  }
  /** 이번에 본 모든 학년도(이 학년도들이 모두 끝나고 남은 파일이 없으면 '모두 맞춤' 표시를 남김, R8C-1) */
  public allOf(years: number[]): void {
    this.allYears = years.slice();
  }
  /** 기록을 쓴다. 쓰지 못하면 false(R6C-1: 조용히 삼키지 않고 안내에 남김) */
  public async flush(): Promise<boolean> {
    if (!this.marks || !this.map) return true;
    let opts: IGrantSaveOpts | undefined;
    // 처음 맞춤이 어디까지 됐는지는 믿는 기록(또는 기록 없음)이고 아직 '모두 맞춤'이 아닐 때만 적는다
    if (this.unrecordedManual && !this.untrusted && !this.classesDone) {
      const years = uniq(this.prevYears.concat(this.doneYears));
      const all = this.allYears;
      // 모든 학년도 폴더를 이번에 끝까지 돌았으면, 이번에 보지 못한 남은 파일(지워졌거나 다시 만들어져 항목 id가 바뀜)은 남은 목록에서 뺀다.
      // 그러지 않으면 그 키가 영영 남아 '모두 맞춤'이 끝내 적히지 않는다(R9C-3). 한 학년도라도 건너뛰었으면(진행 중·담임 명단 없음) 그대로 둔다
      const swept = !!all && all.every((y) => this.doneYears.indexOf(y) >= 0);
      const pending = uniq(this.prevPending.concat(this.pendAdd)).filter(
        (k) => (this.cleared.indexOf(k) < 0 || this.pendAdd.indexOf(k) >= 0) && (!swept || this.seen.indexOf(k) >= 0)
      );
      if (all && all.every((y) => years.indexOf(y) >= 0) && !pending.length) opts = { classes: true };
      else {
        const newYears = this.doneYears.filter((y) => this.prevYears.indexOf(y) < 0);
        const newPend = this.pendAdd.filter((k) => this.prevPending.indexOf(k) < 0);
        const gone = this.prevPending.filter((k) => pending.indexOf(k) < 0);
        if (newYears.length || newPend.length || gone.length)
          opts = {
            ...(newYears.length ? { classYears: uniq(newYears) } : {}),
            ...(newPend.length ? { classPending: uniq(newPend) } : {}),
            ...(gone.length ? { classCleared: uniq(gone) } : {})
          };
      }
    }
    if (!Object.keys(this.changes).length && !opts) return true;
    return this.marks.save(this.changes, opts).then(
      () => true,
      () => false
    );
  }
}

/**
 * '우리 반/{학년도}/학생 정보' 폴더의 반 파일마다 사이트 소유자 그룹 + 관리자 + 그 반 담임만 편집하게 맞춘다(R1C-7).
 * 폴더 자체는 잠그지 않는다(담임이 처음 저장할 때 새 파일을 만들 수 있게). 새로 생긴 파일은 다음에 관리자가 화면을 열 때 잠긴다.
 * viewers(grade, cls): 그 반 담임 메일(undefined면 그 반 파일은 건드리지 않음)
 * marks: 앱이 넣은 권한 기록(없으면 앞 버전처럼 사람은 앱이 넣은 것으로 봄. 그룹·링크는 늘 둠).
 *  기록 줄이 없는 파일은 GrantBook의 규칙대로(처음 맞춤이면 손 공유로 두되 알림, 믿지 못한 기록이면 보류, R5F-4·R6C-1)
 */
export async function lockClassFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  year: number,
  admins: string[],
  viewers: (grade: number, cls: number) => string[] | undefined,
  marks?: IGrantStore
): Promise<IClassLockResult> {
  const book = new GrantBook(marks, true);
  const r = await lockYearFiles(d, loc, year, admins, viewers, book, '', year);
  if (r.waiting) return r;
  // 한 학년도만 보므로 '모두 맞춤' 표시는 남기지 않고 이 학년도를 마쳤는지만 적는다(R8C-1)
  if (r.ok) book.yearDone(year);
  if (!(await book.flush())) return { ...r, ok: false, saveFailed: true };
  return r;
}

/** 한 학년도 반 파일 맞추기(기록은 쓰지 않음: 여러 학년도를 맞출 때 한 번 읽고 한 번 쓰게, R6C-1). tag = 안내에서 파일 앞에 붙일 말 */
async function lockYearFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  year: number,
  admins: string[],
  viewers: (grade: number, cls: number) => string[] | undefined,
  book: GrantBook,
  tag: string,
  fileYear: number
): Promise<IClassLockResult> {
  const out: IClassLockResult = { ok: false, locked: 0, fixed: 0, same: 0, skipped: [], unknown: [] };
  const wait = rolesNotReady();
  if (wait) return { ...out, waiting: true, error: wait };
  const adm = admins.map(lower).filter((x) => /@/.test(x));
  if (!adm.length) return { ...out, error: CLASS_LOCK_FAIL('관리자 메일을 찾지 못해 권한을 맞추지 않았습니다.') };
  if (!loc.folderId) return { ...out, error: CLASS_LOCK_FAIL('앱 설정 폴더를 찾지 못했습니다.') };
  const rel = `${MYCLASS_DIR}/${yearDir(year)}/${DETAIL_DIR}`;
  try {
    let folderId: string;
    try {
      const f = await d.call<{ id: string }>('GET', `/drives/${loc.driveId}/items/${loc.folderId}:/${rel.split('/').map(encodeURIComponent).join('/')}?$select=id`);
      folderId = f.id;
    } catch (e) {
      // 아직 그 학년도 학생 정보 폴더가 없음: 할 일 없음
      if (st(e) === 404) return { ...out, ok: true };
      throw e;
    }
    const files = await listFolderFiles(d, `/drives/${loc.driveId}/items/${folderId}/children?$top=200&$select=id,name,file,sharepointIds`);
    if (!files.length) return { ...out, ok: true };
    const c = await siteCtx(d, files[0].sharepointIds!.siteUrl);
    for (const f of files) {
      const gc = classOfDetailFile(f.name);
      let who: string[] | undefined;
      if (!gc) {
        out.unknown.push(f.name);
        who = [];
      } else {
        who = viewers(gc.grade, gc.cls);
        if (!who) {
          out.skipped.push(`${gc.grade}-${gc.cls}`);
          book.skip(f.sharepointIds!);
          continue;
        }
      }
      const label = `${tag}${gc ? `${gc.grade}-${gc.cls}` : f.name}`;
      const ids = f.sharepointIds!;
      const r = await syncItemRights(d, c, ids, adm.concat(who), await book.of(ids, fileYear));
      book.note(ids, r);
      if (r.kept && r.kept.length) out.foreign = (out.foreign || 0) + 1;
      if (r.keptGroups) out.foreignGroups = (out.foreignGroups || 0) + 1;
      if (r.keptPeople && r.keptPeople.length) {
        out.keptPeople = addUniq(out.keptPeople, r.keptPeople);
        out.keptBy = { ...out.keptBy, [label]: r.keptPeople.slice() };
        if (book.firstFor(ids, fileYear)) {
          out.firstKept = true;
          if (book.absent) out.firstAbsent = true;
        }
      }
      if (r.held && r.held.length) {
        out.heldFiles = (out.heldFiles || 0) + 1;
        out.held = addUniq(out.held, r.held);
        out.heldBy = { ...out.heldBy, [label]: r.held.slice() };
      }
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    return { ...out, ok: true };
  } catch (e) {
    return { ...out, error: CLASS_LOCK_FAIL(lockWhy(e)) };
  }
}

/** '우리 반' 폴더에 있는 학년도(학년도 폴더 이름) */
export async function classFileYears(d: ICenterFolderDeps, loc: IStoreLocation): Promise<number[]> {
  if (!loc.folderId) return [];
  let root: { id: string };
  try {
    root = await d.call<{ id: string }>('GET', `/drives/${loc.driveId}/items/${loc.folderId}:/${encodeURIComponent(MYCLASS_DIR)}?$select=id`);
  } catch (e) {
    if (st(e) === 404) return [];
    throw e;
  }
  const out: number[] = [];
  let next: string | undefined = `/drives/${loc.driveId}/items/${root.id}/children?$top=200&$select=id,name,folder`;
  while (next) {
    const page: { value?: { name?: string; folder?: unknown }[]; '@odata.nextLink'?: string } = await d.call('GET', next);
    ((page && page.value) || []).forEach((x) => {
      const m = x && x.folder ? /^(\d{4})학년도$/.exec(String(x.name || '')) : undefined;
      if (m) out.push(Number(m[1]));
    });
    next = page && page['@odata.nextLink'];
  }
  return out.sort((a, b) => a - b);
}

/**
 * 모든 학년도의 반 파일을 맞춘다(R2F-5): 명단 학년도는 관리자 + 그 반 담임, 다른 학년도(지난 학년도·미리 올린 새 학년도)는 관리자만.
 * viewers가 undefined면(담임 명단을 못 읽었거나 비었거나 지난 학년도 명단) 명단 학년도 파일은 건드리지 않는다(R2C-3).
 * 새 학년도 파일은 명단을 그 학년도로 바꾸면 다시 열 때 담임이 들어간다.
 * ongoing: 아직 끝나지 않은 학년도(2월에 명단을 새 학년도로 미리 바꿨을 때 지금 학년도). 그 학년도 파일은 담임이 아직 쓰므로 건드리지 않는다
 */
export async function lockAllClassFiles(
  d: ICenterFolderDeps,
  loc: IStoreLocation,
  rosterYear: number,
  admins: string[],
  viewers: ((grade: number, cls: number) => string[] | undefined) | undefined,
  marks?: IGrantStore,
  ongoing?: number
): Promise<IClassLockResult> {
  const out: IClassLockResult = { ok: true, locked: 0, fixed: 0, same: 0, skipped: [], unknown: [], years: [], waitYears: [] };
  const wait = rolesNotReady();
  if (wait) return { ...out, ok: false, waiting: true, error: wait };
  // 여러 학년도를 맞춰도 기록은 한 번 읽고 끝에 한 번 쓴다(처음 맞춤 여부가 학년도마다 달라지지 않게, R6C-1)
  const book = new GrantBook(marks, true);
  let years: number[];
  try {
    years = await classFileYears(d, loc);
  } catch (e) {
    return { ...out, ok: false, error: CLASS_LOCK_FAIL(lockWhy(e)) };
  }
  book.allOf(years);
  for (const y of years) {
    if (y !== rosterYear && y === ongoing) continue;
    if (y === rosterYear && !viewers) {
      out.waitYears!.push(y);
      continue;
    }
    const r = await lockYearFiles(d, loc, y, admins, y === rosterYear ? viewers! : () => [], book, y === rosterYear ? '' : `${y}학년도 `, y);
    out.locked += r.locked;
    out.fixed += r.fixed;
    out.same += r.same;
    out.skipped.push(...r.skipped.map((x) => (y === rosterYear ? x : `${y}학년도 ${x}`)));
    out.unknown.push(...r.unknown);
    if (r.foreign) out.foreign = (out.foreign || 0) + r.foreign;
    if (r.foreignGroups) out.foreignGroups = (out.foreignGroups || 0) + r.foreignGroups;
    if (r.keptPeople && r.keptPeople.length) out.keptPeople = addUniq(out.keptPeople, r.keptPeople);
    if (r.keptBy) out.keptBy = { ...out.keptBy, ...r.keptBy };
    if (r.firstKept) out.firstKept = true;
    if (r.firstAbsent) out.firstAbsent = true;
    if (r.held && r.held.length) {
      out.held = addUniq(out.held, r.held);
      out.heldFiles = (out.heldFiles || 0) + (r.heldFiles || 0);
      out.heldBy = { ...out.heldBy, ...r.heldBy };
    }
    if (!r.ok) {
      out.ok = false;
      out.error = r.error;
      // 사이트 소유자가 아니면 다른 학년도도 안 된다
      break;
    }
    book.yearDone(y);
    out.years!.push(y);
  }
  if (!(await book.flush())) {
    out.ok = false;
    out.saveFailed = true;
  }
  return out;
}

/** 반 파일마다 남은 분(접은 '자세히'에 보일 줄, R6F-3). who: 메일 → 이름(R8U-5, 모르면 메일). 없으면 undefined */
function byFileDetail(r: IClassLockResult, who: (mail: string) => string): string | undefined {
  const lines: string[] = [];
  const add = (m: { [file: string]: string[] } | undefined, mark: string): void => {
    Object.keys(m || {})
      .sort((x, y) => x.localeCompare(y, 'ko', { numeric: true }))
      .forEach((k) => lines.push(`${k}${mark}: ${m![k].map(who).join(', ')}`));
  };
  add(r.keptBy, '');
  add(r.heldBy, ' (보류)');
  return lines.length ? lines.join('\n') : undefined;
}

/**
 * 결과 한 줄(관리자 화면). 바꾼 것도 문제도 없으면 undefined.
 * detail: 반 파일마다 남은 분(화면은 접은 '반별로 남은 분' 안에 보임, R6F-3). who: 메일 → 이름(R8U-5: 선생님 목록으로 찾아 '담임과 함께 확인'하기 쉽게)
 */
export function classLockNote(r: IClassLockResult, who: (mail: string) => string = (m) => m): { ok: boolean; text: string; detail?: string } | undefined {
  if (r.error) return { ok: false, text: r.error };
  const parts: string[] = [];
  if (r.locked || r.fixed) parts.push(`학생 정보 파일 ${r.locked + r.fixed}개를 그 반 담임·관리자만 보게 맞췄습니다${r.years && r.years.length > 1 ? '(지난·다음 학년도 파일은 관리자만)' : ''}.`);
  if (r.waitYears && r.waitYears.length && r.oldRoster)
    parts.push(
      `학교 명단이 ${r.oldRoster === 'sure' ? '아직 지난 학년도 것이라' : '지난 학년도 것일 수 있어'} ${r.waitYears.join('·')}학년도 학생 정보 파일 권한은 바꾸지 않고 그대로 두었습니다. 새 학년도 명단으로 바꾼 뒤 이 화면을 다시 열면 맞춥니다.`
    );
  else if (r.waitYears && r.waitYears.length)
    parts.push(`담임 명단을 읽지 못했거나 비어 있어 ${r.waitYears.join('·')}학년도 학생 정보 파일 권한은 그대로 두었습니다(다른 선생님도 열 수 있음). 담임 명단을 확인한 뒤 이 화면을 다시 열어 주세요.`);
  if (r.skipped.length)
    parts.push(`담임 메일을 정하지 못했거나 담임 명단에 없는 반(${r.skipped.join(', ')})의 학생 정보 파일은 담임이 못 열게 될까 봐 그대로 두었습니다(다른 선생님도 열 수 있음). 담임 명단에 담임과 메일을 적어 주세요.`);
  if (r.unknown.length) parts.push(`반을 알 수 없는 파일 ${r.unknown.length}개는 관리자만 보게 맞췄습니다.`);
  if (r.held && r.held.length)
    parts.push(
      `파일 권한 기록을 마지막으로 고친 분을 확인하지 못해, 이번에는 학생 정보 파일 ${r.heldFiles || r.held.length}개에서 아무도 빼지 않았습니다. 앱이 전에 넣었을 수 있는 분(${shortList(r.held.map(who))})이 아직 열 수 있습니다. 이 화면을 한 번 더 열면 지금 담임·관리자가 아닌 분은 빠집니다. 일부러 넣은 분이면 빠진 뒤 SharePoint의 '액세스 관리'에서 다시 넣어 주세요.`
    );
  if (r.foreign) {
    // 사람 메일이 '공유 링크·그룹' 목록처럼 읽히지 않게 따로 적는다(R6U-9). 본문도 '반별로 남은 분'처럼 이름으로(R9U-11)
    const people = r.keptPeople && r.keptPeople.length ? `사람 ${r.keptPeople.length}명(${shortList(r.keptPeople.map(who))})` : '';
    const what = r.foreignGroups ? `앱이 넣지 않은 공유 링크·그룹이 있${people ? `고, 앱이 넣지 않은 ${people}도 있` : ''}어` : `앱이 넣지 않은 ${people || '사람'}이 있어`;
    parts.push(`학생 정보 파일 ${r.foreign}개에 ${what} 그대로 두었습니다(그분들은 계속 열 수 있음).`);
    if (r.firstKept)
      // 기록 파일이 정말 없을 때만 '지워짐'을 말한다. 기록은 있고 학생 정보 파일 표시만 없으면(2.4.0을 처음 올린 학교) 이 버전의 첫 맞춤(R8U-4)
      parts.push(
        (r.firstAbsent
          ? '파일 권한 기록이 없어(처음 맞춤이거나 기록 파일이 지워짐) '
          : '학생 정보 파일을 이 앱 버전에서 처음 맞춰 ') +
          "이미 공유되어 있던 분을 손으로 공유한 분으로 보고 빼지 않았습니다. 앱이 전에 넣은 예전 담임일 수도 있으니 '반별로 남은 분'을 담임과 함께 확인하고, 맞지 않는 분은 SharePoint의 '액세스 관리'에서 빼 주세요. 다음부터는 이 기록대로 맞춥니다."
      );
    else parts.push("손으로 공유한 부담임·상담 선생님 등은 앱이 빼지 않습니다. 필요 없거나, 담임이 바뀐 반에서 예전 담임이 보이면 SharePoint의 '액세스 관리'에서 빼 주세요.");
  }
  if (r.saveFailed)
    parts.push(
      `앱이 넣은 분을 적어 두는 파일 권한 기록(‘${CENTER_FOLDER}/${GRANT_FILE}’)을 저장하지 못했습니다. 이대로면 나중에 담임이 바뀌어도 예전 담임이 빠지지 않을 수 있습니다. 잠시 뒤 이 화면을 다시 열어 주세요. 계속되면 관리자 기록 폴더를 사이트 소유자가 열 수 있는지 확인해 주세요.`
    );
  if (!parts.length) return undefined;
  // 공유 링크·그룹이 남아 여러 분이 열 수 있으면 '정상'으로 보이지 않게(R3C-2). 사이트 소유자가 손으로 넣은 사람만 남았으면 안내만
  // 앱이 넣었을 수 있는 분이 보류로 남았으면(R4C-2), 처음 맞춤으로 손 공유를 두었거나 기록을 저장하지 못했으면(R6C-1)도 '정상'이 아님
  const detail = byFileDetail(r, who);
  return {
    ok: !r.skipped.length && !(r.waitYears && r.waitYears.length && r.oldRoster !== 'sure') && !r.foreignGroups && !(r.held && r.held.length) && !r.firstKept && !r.saveFailed,
    text: parts.join(' '),
    ...(detail ? { detail } : {})
  };
}

// ---------------------------------------------------------------- 연수증 파일(R1F-16)

export interface ICertSyncResult {
  ok: boolean;
  locked: number;
  /** 이미 잠긴 파일인데 담당자가 바뀌어 다시 맞춘 수 */
  fixed: number;
  same: number;
  /** 앱이 넣지 않아 그대로 둔 그룹·공유 링크·사람이 있는 파일 수 */
  foreign?: number;
  /** 권한 기록을 믿지 못해 이번에 빼지 않은, 앱이 넣었을 수 있는 분(메일, R4C-2) */
  held?: string[];
  /** 권한 명단을 믿을 수 없어 아무것도 하지 않음(R2F-1) */
  waiting?: boolean;
  error?: string;
}

/**
 * 연수 폴더 안 연수증 파일마다 사이트 소유자 그룹 + 관리자·그 부서 담당자(managers) + 올린 분만 편집하게 맞춘다.
 * centerFolder.secureCertFiles와 같지만, 이미 잠긴 파일도 담당자가 바뀌었으면 다시 맞춘다(새 담당자는 열고, 떠난 담당자는 빠지게).
 */
export async function syncCertFiles(d: ICenterFolderDeps, driveId: string, folderId: string, managers: string[], marks?: IGrantStore): Promise<ICertSyncResult> {
  const out: ICertSyncResult = { ok: false, locked: 0, fixed: 0, same: 0 };
  const wait = rolesNotReady();
  if (wait) return { ...out, waiting: true, error: wait };
  const want = Array.from(new Set(managers.map(lower).filter((x) => /@/.test(x))));
  if (!want.length) return { ...out, error: '관리자·담당자 메일을 찾지 못해 연수증 파일 권한을 맞추지 않았습니다.' };
  const book = new GrantBook(marks);
  try {
    const files = await listFolderFiles(d, `/drives/${driveId}/items/${folderId}/children?$top=200&$select=id,name,file,createdBy,sharepointIds`);
    if (!files.length) return { ...out, ok: true };
    const c = await siteCtx(d, files[0].sharepointIds!.siteUrl);
    for (const f of files) {
      const by = lower(f.createdBy && f.createdBy.user && f.createdBy.user.email);
      const ids = f.sharepointIds!;
      const r = await syncItemRights(d, c, ids, /@/.test(by) ? want.concat(by) : want, await book.of(ids));
      book.note(ids, r);
      if (r.kept && r.kept.length) out.foreign = (out.foreign || 0) + 1;
      if (r.held && r.held.length) out.held = addUniq(out.held, r.held);
      if (r.broke) out.locked++;
      else if (r.fixed) out.fixed++;
      else out.same++;
    }
    await book.flush();
    return { ...out, ok: true };
  } catch (e) {
    await book.flush();
    const s = st(e);
    const why =
      s === 401 || s === 403
        ? '연수증 파일 권한을 바꾸려면 이 SharePoint 사이트의 소유자여야 합니다. 사이트 소유자인 관리자가 이 연수를 열면 맞춰집니다.'
        : `연수증 파일 권한을 맞추지 못했습니다. 잠시 뒤 이 연수를 다시 열어 주세요. (${friendlyError(e)})`;
    return { ...out, error: why };
  }
}

/** 연수증 파일에 앱이 넣었을 수 있는 분이 보류로 남았을 때 관리자 안내(R4C-2). 없으면 undefined */
export function certHeldNote(r: Pick<ICertSyncResult, 'held'> | undefined): string | undefined {
  if (!r || !r.held || !r.held.length) return undefined;
  return `파일 권한 기록을 마지막으로 고친 분을 확인하지 못해, 이번에는 이 연수의 연수증 파일에서 아무도 빼지 않았습니다. 앱이 전에 넣었을 수 있는 분(${shortList(r.held)})이 아직 열 수 있습니다. 이 연수를 한 번 더 열면 지금 담당자·관리자·올린 분이 아닌 분은 빠집니다.`;
}
