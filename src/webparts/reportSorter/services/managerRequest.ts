import { Graph, friendlyError } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { IAppConfig, IAppData, IAppSettings, IPerson, SETTINGS_FILE, classChangeManagers, effectiveAdmins, enrollManagers, isAdmin, saveSettingsAs } from './config';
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
      settingsKey: 'classChangeManagers',
      feature: 'classChange',
      list: classChangeManagers(cfg, s),
      apply: (x, l) => ({ ...x, classChangeManagers: l })
    },
    {
      key: 'enrollment',
      group: 'enrollment',
      name: '학적변동 입력 담당자',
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

export function requestAutoOn(s: IAppSettings, g: ReqGroup): boolean {
  const m = s.requestAutoApprove;
  return !(isObj(m) && m[g] === false);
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
  const group = (str(x.group) as ReqGroup) || groupOf(role);
  if (!id || !role || !byEmail || STATES.indexOf(state) < 0 || !group || GROUPS.indexOf(group) < 0) return undefined;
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
    reason: strOpt(x.reason)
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
  const head = o.auto ? `ℹ️ <b>[담당자 바로 허락] ${esc(r.roleName)}</b>` : `🙋 <b>[담당자 요청] ${esc(r.roleName)}</b>`;
  const body = o.auto
    ? `${esc(r.by)} 선생님이 ${esc(r.roleName)}를 요청해 '담당자 요청 바로 허락'에 따라 바로 담당자가 되었습니다. 잘못된 요청이면 앱에서 빼 주세요.`
    : `${esc(r.by)} 선생님이 ${esc(r.roleName)}를 요청했습니다. 앱에서 허락 또는 거절을 눌러 주세요.`;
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
    const root = await this.folder();
    if (!root) return [];
    const kids = (await this.graph.listChildren(this.loc.driveId, root.id)).filter((k) => /\.json$/i.test(k.name));
    const read = await pool(kids, 6, (k) => this.readItem(k).catch(() => undefined));
    return read
      .filter((x): x is IManagerRequest => !!x)
      .sort((a, b) => (a.at < b.at ? 1 : a.at > b.at ? -1 : 0));
  }

  public async save(r: IManagerRequest): Promise<void> {
    await writeJson(this.graph, this.loc, `${REQ_DIR}/${safeName(r.id)}.json`, r);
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
      const u = await d.graph.findUser(p.email, p.name);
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
  const all = await d.store.list();
  if (pendingOf(all, roleKey, email)) throw new Error('이미 요청을 보냈습니다. 관리자가 처리할 때까지 기다려 주세요.');
  const auto = requestAutoOn(latest, role.group);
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
  const cur = await d.store.read(id);
  if (!cur) throw new Error('요청을 찾지 못했습니다. 새로 고쳐 주세요.');
  if (myMails(d).indexOf(lower(cur.byEmail)) < 0) throw new Error('내가 보낸 요청만 거둘 수 있습니다.');
  if (cur.state !== 'wait') throw new Error('그사이 관리자가 처리한 요청입니다. 새로 고쳐 주세요.');
  const next: IManagerRequest = { ...cur, state: 'cancel', doneBy: (d.myName || '').trim() || cur.by, doneAt: new Date().toISOString() };
  await d.store.save(next);
  return next;
}

export interface IDecideResult {
  r: IManagerRequest;
  settings?: IAppSettings;
  /** 요청한 분께 채팅을 못 보냈으면 true */
  chatFailed: boolean;
}

export const CHANGED_MSG = '그사이 다른 관리자가 처리했거나 요청한 분이 거둔 요청입니다.';
export const NOT_ADMIN_MSG = '관리자만 담당자 요청을 허락·거절할 수 있습니다.';

/** 관리자 허락·거절 */
export async function decideRequest(d: IReqDeps, id: string, ok: boolean, reason?: string): Promise<IDecideResult> {
  // 관리자인지는 지금 설정 파일로 본다(그사이 관리자에서 빠졌으면 처리하지 않는다)
  const latest = await latestSettings(d, '처리하지 않았습니다');
  if (!isAdmin(d.config, { me: d.data.me, settings: latest })) throw new Error(NOT_ADMIN_MSG);
  const cur = await d.store.read(id);
  if (!cur || cur.state !== 'wait') throw Object.assign(new Error(CHANGED_MSG), { changed: true });
  const role = roleOf(d.config, latest, cur.role);
  if (ok && !role) throw new Error('숨기거나 지운 담당 역할이라 허락할 수 없습니다. 거절해 주세요.');
  const done: IManagerRequest = {
    ...cur,
    state: ok ? 'ok' : 'no',
    doneBy: (d.myName || '').trim() || lower(d.myEmail),
    doneAt: new Date().toISOString(),
    reason: ok ? undefined : clip(reason, NOTE_MAX)
  };
  // 결과를 먼저 적어 둔다(다른 관리자·요청한 분이 그사이 같은 요청을 처리하지 못하게). 담당자 넣기가 실패하면 되돌린다
  await d.store.save(done);
  // 두 관리자가 거의 같이 눌렀으면 나중에 적힌 쪽만 처리한다(파일에 조건부 쓰기가 없어 다시 읽어 확인)
  const check = await d.store.read(id).catch(() => undefined);
  if (check && (check.state !== done.state || check.doneAt !== done.doneAt || check.doneBy !== done.doneBy)) throw Object.assign(new Error(CHANGED_MSG), { changed: true });
  let settings: IAppSettings | undefined;
  if (ok && role && !hasRole(role, cur.byEmail)) {
    try {
      settings = await addToRole(d, cur.role, role, { name: cur.by, email: cur.byEmail });
    } catch (e) {
      await d.store.save(cur).catch(() => undefined);
      throw e;
    }
  }
  audit('managerRequest', ok ? '담당자 허락' : '담당자 거절', 1, `${cur.roleName} ${cur.by}`);
  let chatFailed = false;
  try {
    const u = cur.byId ? { id: cur.byId } : await d.graph.findUser(cur.byEmail, cur.by);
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
