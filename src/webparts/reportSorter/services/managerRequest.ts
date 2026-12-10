import { Graph, IDriveItem, friendlyError, isStatus } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { IAppConfig, IAppData, IAppSettings, IPerson, SETTINGS_FILE, classChangeManagers, effectiveAdmins, enrollManagers, featureState, isAdmin, saveSettingsAs } from './config';
import { featureLink } from './enrollment';
import { audit } from './audit';
import { DUTY_KINDS, dutyManagers } from './duty';
import { deptList, deptManagers, withManagers } from './training';
import { excerpt, pool, safeName } from './circular';

/**
 * 담당자 요청(공통). 선생님이 '담당자 요청'을 보내면 관리자에게 채팅이 가고, 관리자가 앱에서 허락·거절한다.
 * 기능 묶음마다 '담당자 요청 바로 허락'(기본 켬)이 켜져 있으면 요청하자마자 담당자가 되고 관리자에게는 알림만 간다.
 * (지도 당번의 '자동 허락'(당번 바꾸기 요청을 담당자 대신 받아 주기)과는 다른 설정이다)
 *
 *  - 요청: 앱 설정 폴더 '담당자 요청/{번호}.json'
 *  - 바로 허락: 학교 설정 settings.requestAutoApprove[묶음] (없으면 켬)
 */

export const REQ_DIR = '담당자 요청';

export type ReqGroup = 'training' | 'classChange' | 'enrollment' | 'duty';

export const GROUP_NAME: Record<ReqGroup, string> = {
  training: '연수증 제출(부서 연수 담당자)',
  classChange: '수업 변경·시험 감독 안내',
  enrollment: '학적변동 입력',
  duty: '지도 당번'
};
export const GROUPS: ReqGroup[] = ['training', 'classChange', 'enrollment', 'duty'];

/** 요청할 수 있는 담당 역할 하나 */
export interface IRoleDef {
  /** 'classChange', 'enrollment', 'duty:lunch', 'training:d1' */
  key: string;
  group: ReqGroup;
  name: string;
  /** 요청 창의 짧은 이름과 하는 일(당번·감독을 '맡은' 분이 잘못 누르지 않게) */
  short: string;
  desc: string;
  /** 설정 변경 기록 이름(ManagerPicker와 같게) */
  settingsKey: string;
  /** 알림 링크로 열 기능 */
  feature: string;
  list: IPerson[];
  apply: (s: IAppSettings, l: IPerson[]) => IAppSettings;
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();

/** 요청할 수 있는 역할 모두(숨긴 연수 부서는 빼고) */
export function managerRoles(cfg: IAppConfig, s: IAppSettings): IRoleDef[] {
  const out: IRoleDef[] = [
    {
      key: 'classChange',
      group: 'classChange',
      name: '수업 변경·시험 감독 안내 담당자',
      short: '수업 변경·시험 감독 안내 담당',
      desc: '수업 변경과 시험 감독을 정리해 전체 선생님께 안내하는 분(감독을 맡은 선생님이 아닙니다)',
      settingsKey: 'classChangeManagers',
      feature: 'classChange',
      list: classChangeManagers(cfg, s),
      apply: (x, l) => ({ ...x, classChangeManagers: l })
    },
    {
      key: 'enrollment',
      group: 'enrollment',
      name: '학적변동 입력 담당자',
      short: '학적변동 입력 담당',
      desc: '전입·전출 등 학적변동을 엑셀에 기록하고 알리는 분(학생 개인정보를 봅니다)',
      settingsKey: 'enrollment.managers',
      feature: 'enrollment',
      list: enrollManagers(s),
      apply: (x, l) => ({ ...x, enrollment: { ...(x.enrollment || {}), managers: l } })
    }
  ];
  DUTY_KINDS.forEach((k) =>
    out.push({
      key: `duty:${k.key}`,
      group: 'duty',
      name: `${k.name} 담당자`,
      short: `${k.name} 당번표 담당`,
      desc: `${k.name} 당번표를 짜고 바꾸기 요청을 처리하는 분(당번을 서는 선생님이 아닙니다)`,
      settingsKey: `duty.managers.${k.key}`,
      feature: 'duty',
      list: dutyManagers(s, k.key),
      apply: (x, l) => ({ ...x, duty: { ...(x.duty || {}), managers: { ...((x.duty && x.duty.managers) || {}), [k.key]: l } } })
    })
  );
  deptList(s).forEach((d) =>
    out.push({
      key: `training:${d.id}`,
      group: 'training',
      name: `${d.name} 연수 담당자`,
      short: `${d.name} 연수 담당`,
      desc: `${d.name} 연수를 등록하고 연수증 제출을 확인하는 분`,
      settingsKey: `training.managers.${d.id}`,
      feature: 'training',
      list: deptManagers(s, d.id),
      apply: (x, l) => withManagers(x, d.id, l)
    })
  );
  return out;
}

export function roleOf(cfg: IAppConfig, s: IAppSettings, key: string): IRoleDef | undefined {
  return managerRoles(cfg, s).find((r) => r.key === key);
}

export function groupOf(key: string): ReqGroup | undefined {
  const g = key.split(':')[0] as ReqGroup;
  return GROUPS.indexOf(g) >= 0 ? g : undefined;
}

/** 이미 이 역할을 맡았는지(이메일로만. 이름만 적힌 항목은 같은 이름 선생님이 있을 수 있어 '맡음'으로 보지 않는다) */
export function hasRole(r: IRoleDef, email: string): boolean {
  const m = lower(email);
  return !!m && r.list.some((p) => lower(p.email) === m);
}

/** 역할에 넣은 설정(이미 있으면 그대로) */
export function withRolePerson(r: IRoleDef, s: IAppSettings, p: { name: string; email: string }): IAppSettings {
  // 이메일이 없으면 넣지 않는다(이름만 적힌 항목이 되어 같은 이름 선생님에게 권한이 갈 수 있음)
  if (!lower(p.email) || hasRole(r, p.email)) return s;
  // 이름만 적힌 같은 분 항목은 이메일 항목으로 바꾼다(권한이 이메일로만 확인되게)
  const nm = (p.name || '').trim();
  const rest = r.list.filter((x) => !(!lower(x.email) && (x.name || '').trim() === nm));
  return r.apply(s, rest.concat({ name: nm || lower(p.email), email: lower(p.email) }));
}

const isObj = (v: unknown): v is { [k: string]: unknown } => !!v && typeof v === 'object' && !Array.isArray(v);

/** 바로 허락이 처음에 꺼져 있는 묶음(학적변동 담당은 학생 개인정보를 보므로 관리자 허락) */
export const AUTO_DEFAULT_OFF: ReqGroup[] = ['enrollment'];

export function requestAutoOn(s: IAppSettings, g: ReqGroup): boolean {
  const m = s.requestAutoApprove;
  if (isObj(m) && typeof m[g] === 'boolean') return m[g] as boolean;
  return AUTO_DEFAULT_OFF.indexOf(g) < 0;
}

/** 기능이 '관리자만'(점검 중·숨김)이면 담당자가 되어도 들어갈 수 없다 */
export function roleUsable(r: IRoleDef, s: IAppSettings): boolean {
  return featureState(s, r.feature).mode !== 'admin';
}

export function withRequestAuto(s: IAppSettings, g: ReqGroup, on: boolean): IAppSettings {
  // 망가진 값(배열·글)이면 새로 만든다
  return { ...s, requestAutoApprove: { ...(isObj(s.requestAutoApprove) ? s.requestAutoApprove : {}), [g]: on } };
}

/** 글자 수 자르기(이모지 같은 두 칸 글자를 반으로 자르지 않게) */
export function clip(s: string | undefined, max: number): string | undefined {
  const t = Array.from((s || '').trim()).slice(0, max).join('').trim();
  return t || undefined;
}

export interface IManagerRequest {
  id: string;
  /** 역할 키(IRoleDef.key) */
  role: string;
  roleName: string;
  group: ReqGroup;
  by: string;
  byEmail: string;
  byId: string;
  note?: string;
  at: string;
  /** wait = 기다림, ok = 허락, no = 거절, auto = 바로 허락, cancel = 요청한 분이 취소 */
  state: 'wait' | 'ok' | 'no' | 'auto' | 'cancel';
  doneBy?: string;
  doneAt?: string;
  reason?: string;
  /** 바로 허락으로 들어왔다가 관리자가 담당자에서 뺀 요청(다음 요청은 관리자 허락을 받게) */
  removed?: string;
}

export const NOTE_MAX = 100;

export function newRequestId(email: string, now: Date = new Date()): string {
  const p = (n: number): string => String(n).padStart(2, '0');
  const t = `${now.getFullYear()}${p(now.getMonth() + 1)}${p(now.getDate())}-${p(now.getHours())}${p(now.getMinutes())}${p(now.getSeconds())}`;
  const r = Math.floor(Math.random() * 36 * 36 * 36)
    .toString(36)
    .padStart(3, '0');
  return `${t}-${safeName(lower(email).split('@')[0] || 'x').slice(0, 20)}-${r}`;
}

const STATES: IManagerRequest['state'][] = ['wait', 'ok', 'no', 'auto', 'cancel'];
const str = (v: unknown): string => (typeof v === 'string' ? v : '');
const strOpt = (v: unknown): string | undefined => (typeof v === 'string' && v ? v : undefined);

/** 파일에서 읽은 요청 다듬기(망가졌거나 손으로 고친 파일: 꼭 있어야 할 칸이 없거나 상태가 이상하면 버린다) */
export function cleanRequest(x: unknown): IManagerRequest | undefined {
  if (!isObj(x)) return undefined;
  const id = str(x.id);
  const role = str(x.role);
  const byEmail = lower(str(x.byEmail));
  const state = str(x.state) as IManagerRequest['state'];
  // 묶음 칸이 이상하면 역할 키로 되살린다
  const g0 = str(x.group) as ReqGroup;
  const group = GROUPS.indexOf(g0) >= 0 ? g0 : groupOf(role);
  if (!id || !role || !byEmail || STATES.indexOf(state) < 0 || !group) return undefined;
  return {
    id,
    role,
    roleName: str(x.roleName) || role,
    group,
    by: str(x.by) || byEmail,
    byEmail,
    byId: str(x.byId),
    note: strOpt(x.note),
    at: str(x.at),
    state,
    doneBy: strOpt(x.doneBy),
    doneAt: strOpt(x.doneAt),
    reason: strOpt(x.reason),
    removed: strOpt(x.removed)
  };
}

/** 이 역할에 내가 보낸, 아직 기다리는 요청 */
export function pendingOf(list: IManagerRequest[], role: string, email: string): IManagerRequest | undefined {
  return list.find((r) => r.state === 'wait' && r.role === role && lower(r.byEmail) === lower(email));
}

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
const FOOT = (app: string): string => `<p style="color:#888;font-size:12px">이 메시지는 ${esc(app)}에서 자동으로 보냈습니다.</p>`;

/** 관리자에게: 요청(허락·거절 필요) 또는 바로 허락 알림 */
export function requestHtml(o: { r: IManagerRequest; auto: boolean; appName: string; link?: string }): string {
  const { r } = o;
  // 같은 이름 선생님을 가리게 계정 앞부분을 함께
  const by = `${r.by}(${r.byEmail.split('@')[0]})`;
  const head = o.auto ? `ℹ️ <b>[담당자 바로 허락] ${esc(r.roleName)}</b>` : `🙋 <b>[담당자 요청] ${esc(r.roleName)}</b>`;
  const body = o.auto
    ? `${esc(by)} 선생님이 ${esc(r.roleName)}를 요청해 '담당자 요청 바로 허락'에 따라 바로 담당자가 되었습니다. 잘못된 요청이면 앱에서 빼 주세요.`
    : `${esc(by)} 선생님이 ${esc(r.roleName)}를 요청했습니다. 앱에서 허락 또는 거절을 눌러 주세요.`;
  const note = r.note ? `<blockquote>${esc(excerpt(r.note, NOTE_MAX))}</blockquote>` : '';
  return [`<p>${head}</p>`, `<p>${body}</p>`, note, o.link ? `<p><a href="${esc(o.link)}">👉 ${o.auto ? '담당자 보기' : '요청 보기(허락·거절)'}</a></p>` : '', FOOT(o.appName)].join('');
}

/** 요청한 분에게: 허락·거절 결과 */
export function requestResultHtml(o: { r: IManagerRequest; ok: boolean; appName: string; link?: string }): string {
  const { r } = o;
  const head = o.ok ? `✅ <b>[담당자 허락] ${esc(r.roleName)}</b>` : `↩️ <b>[담당자 요청 거절] ${esc(r.roleName)}</b>`;
  const body = o.ok ? `${esc(r.roleName)}가 되었습니다. 앱에서 맡은 기능을 열어 보세요.` : `${esc(r.roleName)} 요청이 거절되었습니다.${r.reason ? ` 까닭: ${esc(r.reason)}` : ''}`;
  return [`<p>${head}</p>`, `<p>${body}</p>`, o.link ? `<p><a href="${esc(o.link)}">👉 앱 열기</a></p>` : '', FOOT(o.appName)].join('');
}

/** 다른 담당자·관리자가 담당자를 바꿨을 때 관리자에게(요청 절차를 건너뛴 변경을 알 수 있게) */
export function handoverHtml(o: { roleName: string; byName: string; added: string[]; removed: string[]; appName: string; link?: string }): string {
  const lines = [o.added.length ? `넣음: ${esc(o.added.join(', '))}` : '', o.removed.length ? `뺌: ${esc(o.removed.join(', '))}` : ''].filter(Boolean).join('<br>');
  return [
    `<p>ℹ️ <b>[담당자 변경] ${esc(o.roleName)}</b></p>`,
    `<p>${esc(o.byName)} 선생님이 담당자를 바꿨습니다.</p>`,
    `<p>${lines}</p>`,
    o.link ? `<p><a href="${esc(o.link)}">👉 담당자 보기</a></p>` : '',
    FOOT(o.appName)
  ].join('');
}

export const CHANGED_MSG = '그사이 다른 관리자가 처리했거나 요청한 분이 거둔 요청입니다.';

export class ManagerRequestStore {
  constructor(
    private graph: Graph,
    private loc: IStoreLocation
  ) {}

  private async folder(): Promise<{ id: string } | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, REQ_DIR);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${REQ_DIR}`);
  }

  /** 파일 하나 읽기. 내용이 망가졌으면 undefined(내려받기 실패는 그대로 던진다) */
  private async readItem(it: { id: string; name: string }): Promise<IManagerRequest | undefined> {
    const buf = await this.graph.downloadItem(it as never, this.loc.driveId);
    if (!(buf instanceof ArrayBuffer)) return cleanRequest(buf);
    const text = new TextDecoder('utf-8').decode(buf).trim();
    if (!text) return undefined;
    try {
      return cleanRequest(JSON.parse(text));
    } catch {
      return undefined;
    }
  }

  /** 요청 모두(최근 것부터). 망가진 파일은 건너뛴다 */
  public async list(): Promise<IManagerRequest[]> {
    return (await this.listFull()).items;
  }

  /**
   * 요청 읽기. mine을 주면 파일 이름에 그 계정 앞부분이 든 것만 읽는다(선생님 화면: 요청이 쌓여도 내 것만 내려받게).
   * failed = 읽지 못한 파일 수(내려받기 실패. 망가진 파일은 세지 않음)
   */
  public async listFull(mine?: string[]): Promise<{ items: IManagerRequest[]; failed: number }> {
    const root = await this.folder();
    if (!root) return { items: [], failed: 0 };
    const marks = (mine || []).map((m) => `-${safeName(lower(m).split('@')[0] || 'x').slice(0, 20)}-`);
    const kids = (await this.graph.listChildren(this.loc.driveId, root.id)).filter((k) => /\.json$/i.test(k.name) && (!marks.length || marks.some((m) => k.name.indexOf(m) >= 0)));
    let failed = 0;
    const read = await pool(kids, 6, (k) =>
      this.readItem(k).catch(() => {
        failed++;
        return undefined;
      })
    );
    const items = read
      .filter((x): x is IManagerRequest => !!x && (!mine || mine.indexOf(lower(x.byEmail)) >= 0))
      .sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
    return { items, failed };
  }

  public async save(r: IManagerRequest): Promise<void> {
    await writeJson(this.graph, this.loc, `${REQ_DIR}/${safeName(r.id)}.json`, r);
  }

  /** 읽은 파일과 eTag(조건부로 바꿔 쓸 때) */
  public async readTagged(id: string): Promise<{ r: IManagerRequest; item: IDriveItem } | undefined> {
    const root = await this.folder();
    if (!root) return undefined;
    const it = await this.graph.childAt(this.loc.driveId, root.id, `${safeName(id)}.json`);
    if (!it) return undefined;
    const r = await this.readItem(it);
    return r ? { r, item: it } : undefined;
  }

  /**
   * 읽은 뒤 아무도 바꾸지 않았을 때만 쓴다(If-Match). 그사이 바뀌었으면 changed 오류.
   * eTag를 쓸 수 없는 곳(400)에서는 그냥 쓴다. 새 eTag를 돌려준다.
   */
  public async saveIf(r: IManagerRequest, item: IDriveItem): Promise<string | undefined> {
    const buf = (() => {
      const b = new TextEncoder().encode(JSON.stringify(r, undefined, 2));
      return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
    })();
    if (item.eTag)
      try {
        const out = await this.graph.call<IDriveItem>('PUT', `/drives/${this.loc.driveId}/items/${item.id}/content`, buf, { 'If-Match': item.eTag });
        return out && out.eTag;
      } catch (e) {
        if (isStatus(e, 412)) throw Object.assign(new Error(CHANGED_MSG), { changed: true });
        if (!isStatus(e, 400)) throw e;
      }
    await this.save(r);
    return undefined;
  }

  public async read(id: string): Promise<IManagerRequest | undefined> {
    const root = await this.folder();
    if (!root) return undefined;
    const it = await this.graph.childAt(this.loc.driveId, root.id, `${safeName(id)}.json`);
    return it ? this.readItem(it) : undefined;
  }
}

// ---------------------------------------------------------------- 보내기·허락·거절(화면과 떼어 시험할 수 있게)

export interface IReqDeps {
  graph: Graph;
  data: Pick<IAppData, 'settingsLoc' | 'me' | 'settings'>;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  myName: string;
  myEmail: string;
  store: ManagerRequestStore;
}

/** 내 계정 이메일들(메일·UPN, 소문자, 겹침 없음) */
export function myMails(d: Pick<IReqDeps, 'myEmail' | 'data'>): string[] {
  const me = d.data.me || ({} as IAppData['me']);
  return [d.myEmail, me.mail, me.userPrincipalName].map((x) => lower(x)).filter((x, i, a) => !!x && a.indexOf(x) === i);
}

/** 이 역할을 내 계정(메일·UPN 어느 쪽이든)으로 맡았는지 */
export function hasRoleAny(r: IRoleDef, mails: string[]): boolean {
  return mails.some((m) => hasRole(r, m));
}

/** 이메일로 계정 찾기: 로그인 계정(UPN)으로 못 찾으면 메일 주소로 한 번 더(이름으로는 찾지 않음) */
async function userByMail(graph: Graph, email: string): Promise<{ id: string } | undefined> {
  const u = await graph.findUser(email);
  if (u) return u;
  const m = lower(email).replace(/'/g, "''");
  const r = await graph.call<{ value: { id: string }[] }>('GET', `/users?$filter=${encodeURIComponent(`mail eq '${m}'`)}&$select=id`);
  return r && r.value && r.value.length === 1 ? r.value[0] : undefined;
}

/** 관리자들에게 채팅(나는 빼고, 이메일 있는 분만, 같은 분은 한 번). 못 보낸 이름 */
async function chatAdmins(d: IReqDeps, settings: IAppSettings, html: string): Promise<{ sent: number; failed: string[] }> {
  const mine = myMails(d);
  const seen: string[] = [];
  const admins = effectiveAdmins(d.config, settings).filter((p) => {
    const m = lower(p.email);
    if (!m || mine.indexOf(m) >= 0 || seen.indexOf(m) >= 0) return false;
    seen.push(m);
    return true;
  });
  let sent = 0;
  const failed: string[] = [];
  for (const p of admins) {
    try {
      // 이메일로만 찾는다(지워진 계정을 이름으로 다시 찾으면 같은 이름 다른 분께 갈 수 있음)
      const u = await userByMail(d.graph, p.email || '');
      if (!u) throw new Error('계정 없음');
      await d.graph.sendOneOnOne(d.data.me.id, u.id, html);
      sent++;
    } catch {
      failed.push(p.name || lower(p.email));
    }
  }
  return { sent, failed };
}

/** 지금 학교 설정 파일(요청·허락 순간의 '바로 허락'·담당자·관리자를 판단하려고 다시 읽음) */
async function latestSettings(d: IReqDeps, what: string): Promise<IAppSettings> {
  try {
    const v = await readJson<IAppSettings>(d.graph, d.data.settingsLoc, SETTINGS_FILE);
    return v && typeof v === 'object' && !Array.isArray(v) ? v : {};
  } catch (e) {
    if (e instanceof SyntaxError) throw new Error(`학교 설정 파일이 손상되어 ${what}. 관리자에게 알려 주세요.`);
    throw new Error(`학교 설정을 읽지 못해 ${what}. ${friendlyError(e)}`);
  }
}

export const ADD_FAILED_MSG = '담당자로 넣지 못했습니다(그사이 다른 분이 설정을 바꿨을 수 있습니다). 앱을 새로 고친 뒤 다시 해 주세요.';

/**
 * 역할에 한 분 넣고 저장(저장할 때 최신 파일을 다시 읽어 넣고 뺀 차이만 합친다). 저장한 뒤 정말 들어갔는지 확인한다.
 * 화면에는 이미 그분이 있는데 그사이 다른 분이 뺀 경우: 그대로 저장하면 '안 바꾼 칸'으로 보여 빠진 채 남으므로 먼저 최신 설정으로 기준을 맞춘다.
 */
async function addToRole(d: IReqDeps, key: string, latestRole: IRoleDef, p: { name: string; email: string }): Promise<IAppSettings> {
  let base = d.data.settings;
  let mine = roleOf(d.config, base, key) || latestRole;
  if (hasRole(mine, p.email) && !hasRole(latestRole, p.email)) {
    base = await saveSettingsAs(d.graph, d.data, base, latestRole.settingsKey, d.myName);
    mine = roleOf(d.config, base, key) || latestRole;
  }
  const next = await saveSettingsAs(d.graph, d.data, withRolePerson(mine, base, p), latestRole.settingsKey, d.myName);
  const after = roleOf(d.config, next, key);
  if (!after || !hasRole(after, p.email)) throw new Error(ADD_FAILED_MSG);
  return next;
}

export interface ISendResult {
  r: IManagerRequest;
  /** 바로 허락되어 바뀐 학교 설정 */
  settings?: IAppSettings;
  /** 관리자 채팅: 보낸 수·못 보낸 이름 */
  sent: number;
  failed: string[];
  /** 바로 허락으로 담당자는 되었는데 요청 기록 파일을 남기지 못함 */
  recordFailed?: boolean;
}

export const NO_EMAIL_MSG = '계정 이메일을 알 수 없어 담당자 요청을 할 수 없습니다. 관리자에게 직접 말씀해 주세요.';

/** 담당자 요청 보내기 */
export async function sendRequest(d: IReqDeps, roleKey: string, note: string): Promise<ISendResult> {
  const email = lower(d.myEmail);
  if (!email) throw new Error(NO_EMAIL_MSG);
  const latest = await latestSettings(d, '요청을 보내지 않았습니다');
  const role = roleOf(d.config, latest, roleKey);
  if (!role) throw new Error('그사이 관리자가 숨기거나 지운 담당 역할입니다. 새로 고쳐 주세요.');
  if (hasRoleAny(role, myMails(d))) throw new Error(`이미 ${role.name}입니다. 앱을 새로 고치면 보입니다.`);
  if (!roleUsable(role, latest)) throw new Error('관리자가 아직 준비 중인 기능이라 담당자 요청을 받지 않습니다.');
  // 내 요청만 읽는다(요청 파일이 쌓여도 빠르게). 못 읽은 파일이 있으면 겹친 요청일 수 있어 보내지 않는다
  const all = await d.store.listFull(myMails(d));
  if (all.failed) throw new Error('지난 요청을 다 읽지 못해 보내지 않았습니다. 잠시 뒤 다시 해 주세요.');
  if (pendingOf(all.items, roleKey, email)) throw new Error('이미 요청을 보냈습니다. 관리자가 처리할 때까지 기다려 주세요.');
  // 관리자가 담당자에서 뺀 적이 있으면 바로 허락하지 않고 관리자 허락을 기다린다
  const wasRemoved = all.items.some((x) => x.role === roleKey && !!x.removed);
  const auto = requestAutoOn(latest, role.group) && !wasRemoved;
  const myName = (d.myName || '').trim() || email;
  const r: IManagerRequest = {
    id: newRequestId(email),
    role: roleKey,
    roleName: role.name,
    group: role.group,
    by: myName,
    byEmail: email,
    byId: d.data.me.id,
    note: clip(note, NOTE_MAX),
    at: new Date().toISOString(),
    state: auto ? 'auto' : 'wait'
  };
  let settings: IAppSettings | undefined;
  let recordFailed = false;
  if (auto) {
    settings = await addToRole(d, roleKey, role, { name: myName, email });
    r.doneBy = '바로 허락';
    r.doneAt = r.at;
    // 담당자는 이미 되었으니 기록 파일을 못 남겨도 관리자에게는 알린다
    try {
      await d.store.save(r);
    } catch {
      recordFailed = true;
    }
  } else await d.store.save(r);
  audit('managerRequest', auto ? '담당자 바로 허락' : '담당자 요청', 1, role.name);
  const link = recordFailed ? featureLink(d.appLink, role.feature) : featureLink(d.appLink, `admin:req:${r.id}`);
  const c = await chatAdmins(d, settings || latest, requestHtml({ r, auto, appName: d.appName, link }));
  return { r, settings, sent: c.sent, failed: c.failed, recordFailed: recordFailed || undefined };
}

/** 요청한 분이 기다리는 요청 거두기 */
export async function cancelRequest(d: IReqDeps, id: string): Promise<IManagerRequest> {
  const got = await d.store.readTagged(id);
  if (!got) throw new Error('요청을 찾지 못했습니다. 새로 고쳐 주세요.');
  const cur = got.r;
  if (myMails(d).indexOf(lower(cur.byEmail)) < 0) throw new Error('내가 보낸 요청만 거둘 수 있습니다.');
  if (cur.state !== 'wait') throw new Error('그사이 관리자가 처리한 요청입니다. 새로 고쳐 주세요.');
  const next: IManagerRequest = { ...cur, state: 'cancel', doneBy: (d.myName || '').trim() || cur.by, doneAt: new Date().toISOString() };
  try {
    await d.store.saveIf(next, got.item);
  } catch (e) {
    if ((e as { changed?: boolean }).changed) throw new Error('그사이 관리자가 처리한 요청입니다. 새로 고쳐 주세요.');
    throw e;
  }
  return next;
}

export interface IDecideResult {
  r: IManagerRequest;
  settings?: IAppSettings;
  /** 요청한 분께 채팅을 못 보냈으면 true */
  chatFailed: boolean;
}

export const NOT_ADMIN_MSG = '관리자만 담당자 요청을 허락·거절할 수 있습니다.';

/** 관리자 허락·거절 */
export async function decideRequest(d: IReqDeps, id: string, ok: boolean, reason?: string): Promise<IDecideResult> {
  // 관리자인지는 지금 설정 파일로 본다(그사이 관리자에서 빠졌으면 처리하지 않는다)
  const latest = await latestSettings(d, '처리하지 않았습니다');
  if (!isAdmin(d.config, { me: d.data.me, settings: latest })) throw new Error(NOT_ADMIN_MSG);
  const got = await d.store.readTagged(id);
  const cur = got && got.r;
  if (!got || !cur || cur.state !== 'wait') throw Object.assign(new Error(CHANGED_MSG), { changed: true });
  const role = roleOf(d.config, latest, cur.role);
  if (ok && !role) throw new Error('숨기거나 지운 담당 역할이라 허락할 수 없습니다. 거절해 주세요.');
  const done: IManagerRequest = {
    ...cur,
    state: ok ? 'ok' : 'no',
    doneBy: (d.myName || '').trim() || lower(d.myEmail),
    doneAt: new Date().toISOString(),
    reason: ok ? undefined : clip(reason, NOTE_MAX)
  };
  // 결과를 먼저 적어 둔다(읽은 뒤 바뀌지 않았을 때만: 다른 관리자·요청한 분이 그사이 처리했으면 멈춤). 담당자 넣기가 실패하면 되돌린다
  const tag = await d.store.saveIf(done, got.item);
  // 두 관리자가 거의 같이 눌렀으면 나중에 적힌 쪽만 처리한다(파일에 조건부 쓰기가 없어 다시 읽어 확인)
  const check = await d.store.read(id).catch(() => undefined);
  if (check && (check.state !== done.state || check.doneAt !== done.doneAt || check.doneBy !== done.doneBy)) throw Object.assign(new Error(CHANGED_MSG), { changed: true });
  let settings: IAppSettings | undefined;
  if (ok && role && !hasRole(role, cur.byEmail)) {
    try {
      settings = await addToRole(d, cur.role, role, { name: cur.by, email: cur.byEmail });
    } catch (e) {
      // 내가 적은 결과가 그대로일 때만 '기다림'으로 되돌린다(그사이 거둔 요청을 되살리지 않게)
      // 조건(eTag)이 없으면 덮어쓰지 않는다(그사이 거둔 요청을 되살리지 않게)
      let back = false;
      // (처음부터 eTag가 없던 곳은 조건 없이 되돌린다)
      if (tag || !got.item.eTag) back = await d.store.saveIf(cur, { ...got.item, eTag: tag } as IDriveItem).then(() => true, () => false);
      if (!back) throw new Error(`${friendlyError(e)} 요청은 '허락'으로 남았지만 담당자로 넣지 못했습니다. 관리 › 역할별 담당자에서 직접 넣어 주세요.`);
      throw e;
    }
  }
  audit('managerRequest', ok ? '담당자 허락' : '담당자 거절', 1, `${cur.roleName} ${cur.by}`);
  let chatFailed = false;
  try {
    const u = cur.byId ? { id: cur.byId } : await d.graph.findUser(cur.byEmail);
    if (!u) throw new Error('계정 없음');
    const r2 = roleOf(d.config, settings || latest, cur.role);
    const link = r2 ? featureLink(d.appLink, r2.feature) : d.appLink;
    await d.graph.sendOneOnOne(d.data.me.id, u.id, requestResultHtml({ r: done, ok, appName: d.appName, link }));
  } catch {
    chatFailed = true;
  }
  return { r: done, settings, chatFailed };
}

/** 담당자 바꾸기(인수인계)를 관리자가 아닌 분이 했을 때 관리자에게 알림 */
export async function notifyHandover(d: IReqDeps, roleName: string, feature: string, added: IPerson[], removed: IPerson[]): Promise<{ sent: number; failed: string[] }> {
  if (!added.length && !removed.length) return { sent: 0, failed: [] };
  const nm = (p: IPerson): string => (p.name || '').trim() || lower(p.email);
  return chatAdmins(
    d,
    d.data.settings,
    handoverHtml({ roleName, byName: (d.myName || '').trim() || lower(d.myEmail), added: added.map(nm), removed: removed.map(nm), appName: d.appName, link: featureLink(d.appLink, feature) })
  );
}

/** 맡은 역할 그만두기(스스로 빼고 관리자에게 알림) */
export async function quitRole(d: IReqDeps, roleKey: string): Promise<IAppSettings> {
  const latest = await latestSettings(d, '바꾸지 않았습니다');
  const role = roleOf(d.config, latest, roleKey) || roleOf(d.config, d.data.settings, roleKey);
  if (!role) throw new Error('그사이 관리자가 숨기거나 지운 담당 역할입니다. 새로 고쳐 주세요.');
  const mails = myMails(d);
  const mine = roleOf(d.config, d.data.settings, roleKey) || role;
  const left = mine.list.filter((p) => mails.indexOf(lower(p.email)) < 0);
  const next = await saveSettingsAs(d.graph, d.data, mine.apply(d.data.settings, left), role.settingsKey, d.myName);
  const after = roleOf(d.config, next, roleKey);
  if (after && hasRoleAny(after, mails)) throw new Error('담당에서 빠지지 못했습니다. 새로 고친 뒤 다시 해 주세요.');
  audit('managerRequest', '담당 그만둠', 1, role.name);
  await notifyHandover(d, role.name, role.feature, [], [{ name: (d.myName || '').trim() || lower(d.myEmail), email: lower(d.myEmail) }]).catch(() => undefined);
  return next;
}

/** 관리자가 담당자에서 빼기(바로 허락으로 잘못 들어온 분) */
export async function removeFromRole(d: IReqDeps, roleKey: string, email: string, reqId?: string): Promise<IAppSettings> {
  const latest = await latestSettings(d, '바꾸지 않았습니다');
  if (!isAdmin(d.config, { me: d.data.me, settings: latest })) throw new Error(NOT_ADMIN_MSG);
  const role = roleOf(d.config, d.data.settings, roleKey) || roleOf(d.config, latest, roleKey);
  if (!role) throw new Error('그사이 숨기거나 지운 담당 역할입니다.');
  const m = lower(email);
  const next = await saveSettingsAs(d.graph, d.data, role.apply(d.data.settings, role.list.filter((p) => lower(p.email) !== m)), role.settingsKey, d.myName);
  audit('managerRequest', '담당자에서 뺌', 1, `${role.name} ${m}`);
  // 요청 기록에 '뺌'을 적어 둔다(다시 요청하면 바로 허락하지 않고 관리자 허락을 기다리게). 못 적어도 빼기는 끝난 것
  if (reqId) {
    const got = await d.store.readTagged(reqId).catch(() => undefined);
    if (got) await d.store.saveIf({ ...got.r, removed: new Date().toISOString() }, got.item).catch(() => undefined);
  }
  return next;
}
