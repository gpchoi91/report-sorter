/**
 * 주간 업무 계획(1.x): 부서 부장·담당자가 월~금·비고를 쓰고, 모든 선생님이 통합 표·부서별·요일별·발표 모드로 본다.
 *
 * 저장
 *  - 부서별 내용: 앱 설정 폴더 '주간 업무 계획/{월요일}/{부서 id}.json' (부서마다 따로라 동시에 써도 서로 덮지 않는다)
 *  - Word: 저장할 때마다 그 주의 모든 부서 내용을 예전 통합 표 모양으로 만들어 바꿔 끼운다
 *    기본 위치: 사이트 문서 '00. DJ, Home/01. DJ/01. 교무기획부/주간 업무 계획/{학년도}/{월 폴더}/(MMDD-MMDD)주간 업무 계획.docx'
 *    관리자가 폴더 링크로 바꿀 수 있다. 테스트 주소는 설정 폴더 안 '주간 업무 계획(테스트)'에만 쓴다(진짜 교무기획부 폴더를 건드리지 않음)
 *  - 작성: 부서 공간의 부서 관리자(부장) + 관리자가 부서마다 지정한 담당자 + 앱 관리자
 *
 * 권한의 한계(W-19): 부서 쓰기 권한(부장·담당자)과 올리는 선생님은 앱 화면에서만 막는다. 앱 설정 폴더에 편집 권한이 있는 분은
 * SharePoint·Graph로 다른 부서 JSON이나 설정을 직접 바꿀 수 있다. 꼭 막아야 하면 폴더 권한을 나누거나 서버(API)를 거쳐 쓰게 해야 한다.
 */
import { Graph, IDriveItem, friendlyError, isStatus } from './graph';
import { CHANNEL_CUT_MSG, mayHaveArrived } from './limits';
import { IAppData, IAppSettings, IPerson } from './config';
import { IJsonTag, IStoreLocation, readJson, readJsonTagged, writeJson, writeJsonIf } from './store';
import { deptSpaces, lower } from './deptSpace';
import { isTestEnv } from './env';
import { htmlEmpty, htmlToText } from './weeklyHtml';

export const WP_FOLDER = '주간 업무 계획';
export const WP_TEST_FOLDER = '주간 업무 계획(테스트)';
/** 기본 Word 저장 위치(사이트 기본 문서 라이브러리 기준) */
export const WP_DEFAULT_PATH = '00. DJ, Home/01. DJ/01. 교무기획부/주간 업무 계획';
export const WP_DAYS = ['월', '화', '수', '목', '금'];
/** 칸 하나 최대 크기(그림 포함, 글자 수) */
export const WP_MAX_CELL = 1500000;
/** 부서 하나(6칸 합계) 최대 크기(그림 포함, 글자 수). 느린 망에서도 한 번에 올라가고 Word가 너무 커지지 않게(W-13) */
export const WP_MAX_TOTAL = 4000000;

export interface IWpDeptSetting {
  /** 주간 업무 계획에서 뺀 부서 */
  off?: boolean;
  /** 통합 표에 붙는 이름표(예: 교무 → <교무>). 없으면 부서 이름 */
  tag?: string;
  /** 부장 말고 더 쓸 수 있는 담당자 */
  writers?: IPerson[];
}

export interface IWeeklyPlanSettings {
  depts?: { [id: string]: IWpDeptSetting };
  /** 발표·통합 표·부서별·Word 순서(부서 id). 없는 부서는 뒤에 부서 묶음 순서로 */
  order?: string[];
  /** Word 저장 폴더 링크(비우면 기본 위치) */
  folderUrl?: string;
  /** 작성 마감: 요일(0=월 … 6=일, 기본 4=금)·시각(기본 16:00). 지나면 안 쓴 부서를 표시 */
  deadline?: { dow?: number; time?: string };
  /** 채널에 올리기: 올릴 Teams 팀·채널 */
  channel?: { teamId: string; channelId: string; teamName: string; channelName: string };
  /** 채널에 올릴 수 있는 선생님(비우면 관리자와 교무 부서의 부장·담당자) */
  posters?: IPerson[];
}

export interface IWpCell {
  html: string;
  /** 같은 내용의 글(피클 API·검색용) */
  text: string;
}

export interface IWpEntry {
  v: 1;
  monday: string;
  deptId: string;
  deptName: string;
  /** 월~금 */
  days: IWpCell[];
  note: IWpCell;
  by?: string;
  byEmail?: string;
  /** 저장한 기기의 시각(화면 표시용. 기기 시계가 틀릴 수 있어 판정에는 rev·revAt을 먼저 쓴다) */
  at?: string;
  /** 서버가 매긴 파일 판(eTag). 읽을 때만 붙이고 파일에는 저장하지 않는다(W-23) */
  rev?: string;
  /** 서버가 적은 파일 고친 시각(lastModifiedDateTime). 읽을 때만 붙이고 저장하지 않는다(W-23) */
  revAt?: string;
}

/** 파일에 쓸 모양(읽을 때 붙인 서버 판 rev·revAt은 뺀다) */
export function entryToSave(e: IWpEntry): IWpEntry {
  const out = { ...e };
  delete out.rev;
  delete out.revAt;
  return out;
}

export interface IWpDept {
  id: string;
  name: string;
  tag: string;
  icon: string;
  off: boolean;
  /** 부장(부서 공간 부서 관리자) */
  heads: IPerson[];
  writers: IPerson[];
}

// ---------------------------------------------------------------- 날짜

const two = (n: number): string => String(n).padStart(2, '0');
function parseIso(iso: string): Date {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(iso || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : new Date(NaN);
}
const isoOf = (d: Date): string => `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;

export function validIso(iso: string): boolean {
  const d = parseIso(iso);
  return !isNaN(d.getTime()) && isoOf(d) === iso;
}

export function addDaysIso(iso: string, n: number): string {
  const d = parseIso(iso);
  d.setDate(d.getDate() + n);
  return isoOf(d);
}

/** 그 날이 든 주의 월요일(토·일은 다음 주 월요일: 주말에 열면 다가올 주를 본다) */
export function mondayOfIso(iso: string, weekendNext: boolean = true): string {
  const d = parseIso(iso);
  const dow = (d.getDay() + 6) % 7; // 0=월
  if (weekendNext && dow >= 5) d.setDate(d.getDate() + (7 - dow));
  else d.setDate(d.getDate() - dow);
  return isoOf(d);
}

export function weekDates(monday: string): string[] {
  return [0, 1, 2, 3, 4].map((i) => addDaysIso(monday, i));
}

/** '월(14일)' */
/** 학사 일정 이름 다듬기: 학년 묶음 '(1, 2)'·'(12)' → '(1,2)' */
export function wpEventName(name: string): string {
  return String(name || '')
    .trim()
    .replace(/\(\s*([1-3](?:\s*[,·]?\s*[1-3]){1,2})\s*\)/g, (_m: string, d: string) => `(${d.replace(/[^1-3]/g, '').split('').join(',')})`);
}

/** 요일 칸 맨 위 한 줄: '학사일정 : 자율22(1,2), 자율20(3)' (일정이 없으면 '') */
export const WP_EVENT_LABEL = '학사일정 : ';
export function wpEventLine(names: string[] | undefined): string {
  const list = (names || []).map(wpEventName).filter(Boolean);
  return list.length ? WP_EVENT_LABEL + list.join(', ') : '';
}

export function dayLabel(monday: string, i: number): string {
  return `${WP_DAYS[i]}(${parseIso(addDaysIso(monday, i)).getDate()}일)`;
}

/** 학년도: 3~12월은 그해, 1~2월은 전해 */
export function schoolYearOf(monday: string): number {
  const d = parseIso(monday);
  return d.getMonth() + 1 >= 3 ? d.getFullYear() : d.getFullYear() - 1;
}

const LETTERS = ['가', '나', '다', '라', '마', '바', '사', '아', '자', '차', '카', '타'];
/** 월 폴더 이름(학년도 순서 가~타). 주는 월요일이 든 달에 넣는다. 예: '차. 2026년 12월', '카. 2027년 1월(동계방학 기간)' */
export function monthFolderName(monday: string): string {
  const d = parseIso(monday);
  const m = d.getMonth() + 1;
  const i = (m + 9) % 12; // 3월=0 … 2월=11
  return `${LETTERS[i]}. ${d.getFullYear()}년 ${m}월${m === 1 ? '(동계방학 기간)' : ''}`;
}

/** '(1214-1218)주간 업무 계획.docx' */
export function weekFileName(monday: string): string {
  const a = parseIso(monday);
  const b = parseIso(addDaysIso(monday, 4));
  return `(${two(a.getMonth() + 1)}${two(a.getDate())}-${two(b.getMonth() + 1)}${two(b.getDate())})주간 업무 계획.docx`;
}

/** 학년도 폴더 안 상대 경로: '2026학년도/차. 2026년 12월/(1214-1218)주간 업무 계획.docx' */
export function weekRelPath(monday: string): string {
  return `${schoolYearOf(monday)}학년도/${monthFolderName(monday)}/${weekFileName(monday)}`;
}

/** '2026.12.14.(월) ~ 12.18.(금)' */
export function weekRangeText(monday: string): string {
  const a = parseIso(monday);
  const b = parseIso(addDaysIso(monday, 4));
  return `${a.getFullYear()}.${a.getMonth() + 1}.${a.getDate()}.(월) ~ ${b.getFullYear() !== a.getFullYear() ? `${b.getFullYear()}.` : ''}${b.getMonth() + 1}.${b.getDate()}.(금)`;
}

// ---------------------------------------------------------------- 설정·부서·권한

export function wpSettings(s: IAppSettings): IWeeklyPlanSettings {
  const v = (s as { weeklyPlan?: unknown }).weeklyPlan;
  return v && typeof v === 'object' && !Array.isArray(v) ? (v as IWeeklyPlanSettings) : {};
}

function deptSetting(s: IAppSettings, id: string): IWpDeptSetting {
  const all = wpSettings(s).depts;
  const v = all && typeof all === 'object' && Object.prototype.hasOwnProperty.call(all, id) ? all[id] : undefined;
  return v && typeof v === 'object' ? v : {};
}

const people = (l: unknown): IPerson[] => (Array.isArray(l) ? l.filter((p) => !!p && typeof p === 'object' && typeof (p as IPerson).name === 'string') : []);

/**
 * 주간 업무 계획 부서 목록(발표 순서). off 포함.
 * 순서: 설정의 order → 나머지는 부서 묶음 순서(정하지 않았으면 교무기획부가 맨 앞)
 */
export function wpDepts(s: IAppSettings): IWpDept[] {
  const list = deptSpaces(s).map((d) => {
    const ds = deptSetting(s, d.id);
    const tag = typeof ds.tag === 'string' && ds.tag.trim() ? ds.tag.trim() : d.name.replace(/부$/, '');
    return { id: d.id, name: d.name, icon: d.icon, tag, off: ds.off === true, heads: d.managers, writers: people(ds.writers) };
  });
  return orderDepts(list, wpSettings(s).order);
}

export function orderDepts<T extends { id: string; name: string }>(list: T[], order: unknown): T[] {
  const ord = Array.isArray(order) ? order.filter((x): x is string => typeof x === 'string') : [];
  const rank = (d: T, i: number): number => {
    const k = ord.indexOf(d.id);
    if (k >= 0) return k;
    // 정하지 않은 부서: 교무(기획)부 먼저, 그다음 부서 묶음 순서
    return ord.length + (/^교무/.test(d.name) ? 0 : 1) * 1000 + i;
  };
  return list.map((d, i) => ({ d, r: rank(d, i) })).sort((a, b) => a.r - b.r).map((x) => x.d);
}

/** 순서 목록에서 i번째를 위(-1)·아래(+1)로 */
export function moveOrder(ids: string[], i: number, dir: -1 | 1): string[] {
  const j = i + dir;
  if (i < 0 || j < 0 || i >= ids.length || j >= ids.length) return ids.slice();
  const out = ids.slice();
  const t = out[i];
  out[i] = out[j];
  out[j] = t;
  return out;
}

/** 설정에 부서 하나의 값 바꾸기 */
export function withWpDept(s: IAppSettings, id: string, patch: Partial<IWpDeptSetting>): IAppSettings {
  const wp = wpSettings(s);
  const depts = { ...(wp.depts || {}) };
  depts[id] = { ...(depts[id] || {}), ...patch };
  return { ...s, weeklyPlan: { ...wp, depts } } as IAppSettings;
}

export function withWp(s: IAppSettings, patch: Partial<IWeeklyPlanSettings>): IAppSettings {
  return { ...s, weeklyPlan: { ...wpSettings(s), ...patch } } as IAppSettings;
}

/** 이 부서를 쓸 수 있는지(이메일로만): 부장·담당자. 관리자는 따로 */
export function canWriteDept(d: IWpDept, myMail: string): boolean {
  const me = lower(myMail);
  return !!me && d.heads.concat(d.writers).some((p) => lower(p.email) === me);
}

/** 이 부서의 담당자를 정할 수 있는지: 관리자 또는 그 부서 부장 */
export function canAssignDept(d: IWpDept, myMail: string, admin: boolean): boolean {
  const me = lower(myMail);
  return admin || (!!me && d.heads.some((p) => lower(p.email) === me));
}

/** 채널에 올릴 수 있는지: 관리자, 올리기 담당자, (담당자를 안 정했으면) 교무 부서의 부장·담당자 */
export function canPostWp(s: IAppSettings, myMail: string, admin: boolean): boolean {
  if (admin) return true;
  const me = lower(myMail);
  if (!me) return false;
  const posters = wpSettings(s).posters || [];
  if (posters.length) return posters.some((p) => lower(p.email) === me);
  return wpDepts(s).some((d) => /^교무/.test(d.name) && canWriteDept(d, me));
}

function escHtml(t: string): string {
  return t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** 채널 게시 기본 제목(배너 제목) */
export function wpPostTitle(monday: string): string {
  return `주간 업무 계획 (${weekRangeText(monday)})`;
}

/** 채널 게시 본문: 안내 글 + 앱에서 보기·PDF 링크(https만) */
export function wpPostHtml(o: { text: string; viewUrl?: string; pdfUrl?: string }): string {
  const ok = (u?: string): u is string => !!u && /^https:\/\//i.test(u);
  const lines = o.text
    .split(/\r?\n/)
    .map((l) => `<p>${escHtml(l) || '&nbsp;'}</p>`)
    .join('');
  const links: string[] = [];
  if (ok(o.viewUrl)) links.push(`<a href="${escHtml(o.viewUrl)}">📅 앱에서 이번 주 보기</a>`);
  if (ok(o.pdfUrl)) links.push(`<a href="${escHtml(o.pdfUrl)}">📄 PDF 파일 보기</a>`);
  return lines + (links.length ? `<p>${links.join(' &nbsp;|&nbsp; ')}</p>` : '');
}

/** 내가 쓸 수 있는 부서(관리자는 켠 부서 모두) */
export function myWriteDepts(s: IAppSettings, myMail: string, admin: boolean): IWpDept[] {
  return wpDepts(s).filter((d) => !d.off && (admin || canWriteDept(d, myMail)));
}

/** 마감 시각(그 주 금요일 16:00 기본)이 지났는지 */
export function deadlineOf(s: IAppSettings, monday: string): Date {
  const dl = wpSettings(s).deadline || {};
  const dow = typeof dl.dow === 'number' && dl.dow >= 0 && dl.dow <= 6 ? dl.dow : 4;
  const tm = /^(\d{1,2}):(\d{2})$/.exec(dl.time || '') || ['', '16', '00'];
  // 마감은 '그 주를 쓰는' 앞 주의 요일(월요일 회의 전에 쓰므로): 월요일 - 7일 + dow
  const d = parseIso(addDaysIso(monday, dow - 7));
  d.setHours(Number(tm[1]), Number(tm[2]), 0, 0);
  return d;
}

export function deadlineText(s: IAppSettings): string {
  const dl = wpSettings(s).deadline || {};
  const dow = typeof dl.dow === 'number' && dl.dow >= 0 && dl.dow <= 6 ? dl.dow : 4;
  return `${['월', '화', '수', '목', '금', '토', '일'][dow]}요일 ${dl.time && /^\d{1,2}:\d{2}$/.test(dl.time) ? dl.time : '16:00'}`;
}

// ---------------------------------------------------------------- 내용

export function emptyCell(): IWpCell {
  return { html: '', text: '' };
}

export function cellOf(html: string): IWpCell {
  return htmlEmpty(html) ? emptyCell() : { html, text: htmlToText(html) };
}

function cleanCell(raw: unknown): IWpCell {
  const c = raw && typeof raw === 'object' ? (raw as { html?: unknown; text?: unknown }) : {};
  const html = typeof c.html === 'string' ? c.html : '';
  const text = typeof c.text === 'string' ? c.text : html ? htmlToText(html) : '';
  return { html, text };
}

export function cleanEntry(raw: unknown, monday: string, deptId: string, deptName: string): IWpEntry {
  const r = raw && typeof raw === 'object' ? (raw as Record<string, unknown>) : {};
  const days = Array.isArray(r.days) ? r.days : [];
  return {
    v: 1,
    monday,
    deptId,
    deptName: typeof r.deptName === 'string' && r.deptName ? r.deptName : deptName,
    days: [0, 1, 2, 3, 4].map((i) => cleanCell(days[i])),
    note: cleanCell(r.note),
    by: typeof r.by === 'string' ? r.by : undefined,
    byEmail: typeof r.byEmail === 'string' ? r.byEmail : undefined,
    at: typeof r.at === 'string' ? r.at : undefined
  };
}

export function entryEmpty(e: IWpEntry | undefined): boolean {
  return !e || (e.days.every((c) => htmlEmpty(c.html)) && htmlEmpty(e.note.html));
}

const entryRel = (monday: string, deptId: string): string => `${WP_FOLDER}/${monday}/${deptId}.json`;

/** 저장 폴더 안 하위 폴더의 자식 목록(없으면 빈 목록) */
async function listRel(graph: Graph, loc: IStoreLocation, rel: string): Promise<IDriveItem[]> {
  const it = loc.folderId ? await graph.childAt(loc.driveId, loc.folderId, rel) : await graph.getItemByPath(loc.driveId, `${loc.path}/${rel}`);
  if (!it) return [];
  return graph.listChildren(loc.driveId, it.id);
}

/** 그 주의 부서별 내용과 읽지 못한 부서(없음·빈 파일은 '안 씀', 그 밖의 오류는 failed) */
export interface IWeekRead {
  entries: { [deptId: string]: IWpEntry };
  /** 읽지 못한 부서 이름(일시 오류·깨진 JSON 등) */
  failed: string[];
}

/** 그 주에 읽지 못한 부서가 있다(그 부서를 '안 쓴 부서'로 보거나 빠진 채 Word를 만들지 않게, W-3) */
export class WpWeekReadError extends Error {
  public readonly code: string = 'wpWeekRead';
  public readonly status: number = 503;
  public readonly failed: string[];
  public readonly partial: { [deptId: string]: IWpEntry };
  constructor(failed: string[], partial: { [deptId: string]: IWpEntry }) {
    super(`${failed.join(', ')} 계획을 읽지 못했습니다. 잠시 뒤 다시 해 주세요.`);
    Object.setPrototypeOf(this, WpWeekReadError.prototype);
    this.name = 'WpWeekReadError';
    this.failed = failed;
    this.partial = partial;
  }
}

export function isWeekReadError(e: unknown): e is WpWeekReadError {
  return !!e && typeof e === 'object' && (e as { code?: string }).code === 'wpWeekRead';
}

/** 그 주의 부서별 내용. 404(없음)만 '안 씀'으로 보고, 다른 오류(일시 장애·깨진 JSON)는 failed에 모은다 */
export async function readWeek(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'settings'>, monday: string): Promise<IWeekRead> {
  const depts = wpDepts(data.settings);
  const files = await listRel(graph, data.settingsLoc, `${WP_FOLDER}/${monday}`).catch((e) => {
    if (isStatus(e, 404)) return [] as IDriveItem[];
    throw e;
  });
  const out: { [id: string]: IWpEntry } = {};
  const failed: string[] = [];
  await Promise.all(
    files
      .filter((f) => /\.json$/i.test(f.name))
      .map(async (f) => {
        const id = f.name.replace(/\.json$/i, '');
        const d = depts.find((x) => x.id === id);
        try {
          // readJson은 404만 '없음'(undefined)으로 바꾸고 나머지는 던진다
          const raw = await readJson<unknown>(graph, data.settingsLoc, entryRel(monday, id));
          // 서버가 매긴 판·시각을 붙인다(Word를 다시 만들지 판정할 때 기기 시계 대신, W-23)
          if (raw) out[id] = { ...cleanEntry(raw, monday, id, d ? d.name : id), rev: f.eTag || undefined, revAt: f.lastModifiedDateTime || undefined };
        } catch {
          failed.push(d ? d.name : id);
        }
      })
  );
  return { entries: out, failed: failed.sort() };
}

/** 그 주의 부서별 내용(켠 부서 순서). 쓰지 않은 부서는 빠진다. 읽지 못한 부서가 있으면 WpWeekReadError(읽은 것은 partial에) */
export async function loadWeek(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'settings'>, monday: string): Promise<{ [deptId: string]: IWpEntry }> {
  const r = await readWeek(graph, data, monday);
  if (r.failed.length) throw new WpWeekReadError(r.failed, r.entries);
  return r.entries;
}

/** 내용이 있는 주(월요일) 목록, 최근 주 먼저. 폴더가 아직 없으면 빈 목록, 읽지 못하면 던진다(R6A-3) */
export async function listWeeks(graph: Graph, loc: IStoreLocation): Promise<string[]> {
  const items = await listRel(graph, loc, WP_FOLDER);
  return items
    .map((i) => i.name)
    .filter((n) => /^\d{4}-\d{2}-\d{2}$/.test(n) && validIso(n))
    .sort()
    .reverse();
}

/** 통째로 저장(읽은 뒤 누가 바꿨는지 보지 않음). 화면 저장은 saveEntryIf를 쓴다 */
export async function saveEntry(graph: Graph, loc: IStoreLocation, e: IWpEntry): Promise<void> {
  await writeJson(graph, loc, entryRel(e.monday, e.deptId), entryToSave(e));
}

/**
 * 읽을 때의 판(tag)일 때만 저장한다(tag가 없으면 아직 아무도 안 쓴 부서일 때만).
 * 그사이 같은 부서를 다른 분(또는 다른 기기)이 저장했으면 StoreConflictError: 앞 사람 내용을 덮지 않는다. 새 판을 돌려준다.
 */
export async function saveEntryIf(graph: Graph, loc: IStoreLocation, e: IWpEntry, tag: IJsonTag | undefined): Promise<IJsonTag> {
  return writeJsonIf(graph, loc, entryRel(e.monday, e.deptId), entryToSave(e), tag);
}

/**
 * 그 주 내용의 지문(부서마다 서버 판). Word를 만든 사이에 다른 부서가 저장했는지 견줄 때 쓴다.
 * 부서마다 파일이 따로라 서로의 칸을 덮어쓰지는 않지만, 거의 같은 때 저장하면 먼저 만든 Word가 나중 것을 덮을 수 있어 다시 만든다.
 * 서버 판(rev: eTag, 없으면 서버 시각 revAt)을 먼저 쓴다. 기기 시계(at)는 틀린 기기가 있으면 판정이 흔들려 마지막에만(W-23)
 */
export function weekStamp(entries: { [deptId: string]: IWpEntry }): string {
  return Object.keys(entries)
    .sort()
    .map((k) => {
      const e = entries[k];
      return `${k}@${e.rev || e.revAt || e.at || ''}`;
    })
    .join('|');
}

/**
 * 다시 읽은 그 주 내용에 방금 저장한 내 부서 것을 맞춘다(목록이 아직 옛것이면 내 것을 씀).
 * 같은 판이면 그대로, 둘 다 서버 시각이 있으면 서버 시각으로 더 새것을 고른다(기기 시계에 기대지 않음, W-23).
 * 서버 시각을 모르면 예전처럼 기기 시각으로.
 */
export function withMine(all: { [deptId: string]: IWpEntry }, mine: IWpEntry): { [deptId: string]: IWpEntry } {
  const cur = all[mine.deptId];
  const out = { ...all };
  if (!cur) out[mine.deptId] = mine;
  else if (cur.rev && mine.rev && cur.rev === mine.rev) out[mine.deptId] = cur;
  else if (cur.revAt && mine.revAt) {
    if (Date.parse(cur.revAt) < Date.parse(mine.revAt)) out[mine.deptId] = mine;
  } else if ((cur.at || '') < (mine.at || '')) out[mine.deptId] = mine;
  return out;
}

/**
 * 그 주 모든 부서 내용으로 Word를 다시 만든다(W-3·W-4).
 * - 처음 읽기가 실패하면(일부 부서를 못 읽음 포함) 오류를 그대로 던진다: 빠진 부서가 있는 Word로 덮지 않게.
 * - 만든 뒤 다시 읽어 그사이 다른 부서가 저장했으면 다시 만든다(최대 3번).
 * - 다시 읽기가 실패하면 한 번 더 읽고, 그래도 실패하거나 3번째에도 바뀌면 stale(최신이 아닐 수 있음)로 알린다.
 */
export async function rebuildWord(o: {
  load: () => Promise<{ [deptId: string]: IWpEntry }>;
  /** 방금 저장한 내 부서(목록이 아직 옛것이어도 넣음) */
  mine?: IWpEntry;
  build: (all: { [deptId: string]: IWpEntry }) => Promise<ArrayBuffer>;
  upload: (doc: ArrayBuffer) => Promise<IDriveItem>;
}): Promise<{ item: IDriveItem; stale: boolean }> {
  const fix = (all: { [deptId: string]: IWpEntry }): { [deptId: string]: IWpEntry } => (o.mine ? withMine(all, o.mine) : all);
  let all = fix(await o.load());
  let item: IDriveItem | undefined;
  let stale = false;
  for (let n = 0; n < 3; n++) {
    item = await o.upload(await o.build(all));
    let again: { [deptId: string]: IWpEntry } | undefined;
    try {
      again = fix(await o.load());
    } catch {
      again = await o.load().then(fix, () => undefined);
    }
    if (!again) {
      stale = true;
      break;
    }
    if (weekStamp(again) === weekStamp(all)) break;
    all = again;
    if (n === 2) stale = true;
  }
  return { item: item as IDriveItem, stale };
}

/**
 * 채널 올리기 실패 안내(단계별, W-15). step: PDF 만들기·첨부 올리기·글 올리기. scopes: 403일 때 토큰에 있는 권한.
 * text는 올리는 선생님께 보이는 말, admin은 관리자만 할 수 있는 일(영어 권한 이름·Entra 안내, 화면에서는 접어 둠, R2U-15)
 */
export function wpPostFail(step: 'pdf' | 'attach' | 'post', e: unknown, scopes?: string[], fileName?: string): { text: string; admin?: string } {
  const err = (e || {}) as { status?: number; message?: string };
  const m = err.message || '';
  const why = friendlyError(e);
  if (step === 'pdf') return { text: `PDF 파일을 만들지 못해 올리지 않았습니다. ‘PDF 파일 링크’를 끄고 올리거나, 잠시 뒤 다시 해 보세요. (${why})` };
  if (step === 'attach')
    return { text: `첨부파일${fileName ? ` ‘${fileName}’` : ''}을 올리지 못해 글을 올리지 않았습니다. 그 주 폴더에 쓸 권한이 있는지 확인하거나, 그 첨부를 빼고 다시 해 보세요. (${why})` };
  if (mayHaveArrived(e)) return { text: CHANNEL_CUT_MSG };
  if (err.status === 404) return { text: '채널을 찾지 못했습니다. 채널이 지워졌거나 이름이 바뀌었을 수 있습니다. 관리자에게 채널을 다시 정해 달라고 해 주세요.' };
  if (err.status === 403 || /403|Forbidden|denied|consent|Privilege/i.test(m)) {
    if (!scopes) return { text: `채널에 올릴 권한이 없습니다. 그 팀의 구성원인지 확인해 주세요. (${why})` };
    const has = scopes.some((x) => x.toLowerCase() === 'channelmessage.send');
    return has
      ? {
          text: '채널에 올리지 못했습니다. 이 팀의 구성원인지, 채널이 관리(모더레이션) 중이거나 소유자만 글을 쓸 수 있게 되어 있지 않은지 확인해 주세요.',
          admin: '앱의 채널 글쓰기 권한(ChannelMessage.Send)은 로그인 토큰에 있습니다. 팀·채널 설정(구성원, 채널 관리, 게시 권한)을 확인해 주세요.'
        }
      : {
          text: '채널에 올릴 권한이 앱에 아직 없습니다. 관리자에게 이 화면을 보여 주세요.',
          admin: `로그인 토큰에 채널 글쓰기 권한(ChannelMessage.Send)이 없습니다. Entra 앱에 이 위임 권한을 추가하고 관리자 동의를 누른 뒤, 앱을 완전히 닫았다 다시 열어 주세요.${
            scopes.length ? ` (지금 권한: ${scopes.join(', ')})` : ''
          }`
        };
  }
  return { text: `채널에 올리지 못했습니다. (${why})` };
}

/**
 * 'Word만 다시 만들기'가 필요한 주(R4U-3). 내용은 저장했는데 Word를 못 만든 주(월요일)를 이 기기에 적어 두어,
 * 앱이 새 버전으로 바뀌어 다시 연 뒤에도 그 주 계획을 열면 'Word만 다시 만들기' 단추가 다시 보이게 한다. 30일 지나면 버림.
 */
export const WORD_RETRY_KEY = 'rs-wp-word-retry';
const WORD_RETRY_KEEP_MS = 30 * 24 * 60 * 60 * 1000;
type MiniStorage = Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>;
function defaultStorage(): MiniStorage | undefined {
  try {
    return typeof localStorage !== 'undefined' ? localStorage : undefined;
  } catch {
    return undefined;
  }
}
function readRetryMarks(st: MiniStorage | undefined, now: number): { [monday: string]: number } {
  if (!st) return {};
  try {
    const raw = JSON.parse(st.getItem(WORD_RETRY_KEY) || '{}') as { [monday: string]: number };
    const out: { [monday: string]: number } = {};
    Object.keys(raw || {}).forEach((k) => {
      const at = Number(raw[k]);
      if (/^\d{4}-\d{2}-\d{2}$/.test(k) && at && now - at < WORD_RETRY_KEEP_MS) out[k] = at;
    });
    return out;
  } catch {
    return {};
  }
}
/** 그 주에 'Word만 다시 만들기'가 남아 있는지 */
export function needsWordRetry(monday: string, st: MiniStorage | undefined = defaultStorage(), now: number = Date.now()): boolean {
  return !!readRetryMarks(st, now)[monday];
}
/** on = Word를 못 만듦(남겨 둠), off = 만들었음(지움) */
export function markWordRetry(monday: string, on: boolean, st: MiniStorage | undefined = defaultStorage(), now: number = Date.now()): void {
  if (!st) return;
  const m = readRetryMarks(st, now);
  if (on) m[monday] = now;
  else delete m[monday];
  try {
    if (Object.keys(m).length) st.setItem(WORD_RETRY_KEY, JSON.stringify(m));
    else st.removeItem(WORD_RETRY_KEY);
  } catch {
    /* 저장소를 못 쓰면 이 창에서만 */
  }
}
/**
 * 앱이 새 버전으로 바뀌어 Word를 못 만들었을 때(R5U-4). 탭 이름(‘✏️ 이번 주 작성하기’)을 그대로 쓰고,
 * 다시 나오게 하는 표시는 이 기기에만 남는다는 것(다른 기기에서는 다시 저장)을 함께 알린다
 */
export const WORD_RETRY_RELOAD_TEXT =
  '앱이 새 버전으로 바뀌어 Word를 만들지 못했습니다. 앱을 닫았다 다시 연 뒤 이 기기에서 ‘✏️ 이번 주 작성하기’로 이 주를 열면 ‘Word만 다시 만들기’ 단추가 다시 나옵니다. 그 단추를 눌러 주세요. 다른 기기(휴대폰 등)에서는 이 단추가 나오지 않으니, 아무 칸이나 고쳐 다시 저장하면 Word를 새로 만듭니다.';

/** 다시 연 뒤 그 주 계획을 열었을 때 보이는 안내('Word만 다시 만들기' 단추와 함께) */
export const WORD_RETRY_LEFT_TEXT = '지난번에 이 주 계획 내용은 저장했지만 Word 파일을 만들지 못했습니다. ‘Word만 다시 만들기’를 눌러 주세요.';

/** 채널 올리기 실패 문구 한 줄(선생님 안내 뒤에 관리자용 자세히를 붙임). 화면은 wpPostFail로 둘을 나눠 보인다 */
export function wpPostFailText(step: 'pdf' | 'attach' | 'post', e: unknown, scopes?: string[], fileName?: string): string {
  const r = wpPostFail(step, e, scopes, fileName);
  return r.admin ? `${r.text} (관리자용: ${r.admin})` : r.text;
}

/** 저장 충돌 안내(누가 먼저 저장했는지에 맞춘 말, R1U-6·R2U-14) */
export interface IWpConflictText {
  /** me = 같은 계정이 다른 창·기기에서, other = 다른 분이, gone = 파일이 바뀌었거나 지워져 누가 했는지 모름 */
  kind: 'me' | 'other' | 'gone';
  /** 막대 첫 문장 */
  head: string;
  /** 앞 저장 내용 보기 단추(보기·접기) */
  show: string;
  hide: string;
  /** '다시 불러오기' 확인 */
  reloadAsk: string;
  /** '내 내용으로 저장' 확인(누구의 무엇이 지워지는지) */
  overwriteAsk: string;
}

/** latest: 충돌 뒤 다시 읽은 그 부서 내용(못 읽었거나 파일이 없으면 undefined), myMail: 내 계정, when: 앞 저장 때 */
export function wpConflictText(latest: IWpEntry | undefined, myMail: string, when?: string): IWpConflictText {
  const at = when ? `(${when})` : '';
  const keep = '내 글이 필요하면 먼저 ‘내 글 복사’를 눌러 두세요(불러온 뒤에도 아래에 잠시 남겨 둡니다). 불러올까요?';
  if (!latest)
    return {
      kind: 'gone',
      head: '그사이 이 부서 계획 파일이 바뀌었거나 지워졌습니다. 내가 쓴 내용은 아직 저장하지 않았습니다. 다시 불러와 지금 파일을 확인하거나, 꼭 필요하면 내 내용으로 저장하세요.',
      show: '',
      hide: '',
      reloadAsk: `지금 쓴 내용은 사라지고 지금 파일 내용(지워졌으면 빈 칸)을 불러옵니다. ${keep}`,
      overwriteAsk: '지금 파일에 무엇이 있든 내 내용으로 저장합니다(파일이 지워졌으면 새로 만듭니다). 내 내용으로 저장할까요?'
    };
  const mine = !!myMail && !!latest.byEmail && latest.byEmail.trim().toLowerCase() === myMail.trim().toLowerCase();
  if (mine)
    return {
      kind: 'me',
      head: `다른 창(또는 다른 기기)에서 내가 이 부서 계획을 먼저 저장했습니다${at}. 이 창의 내용은 아직 저장하지 않았습니다. 그때 저장한 내용을 보고, 이 창의 글을 복사해 둔 뒤 불러와 다시 쓰거나, 꼭 필요하면 이 창의 내용으로 저장하세요.`,
      show: '그때 저장한 내 내용 보기',
      hide: '그때 저장한 내 내용 접기',
      reloadAsk: `이 창에 쓴 내용은 사라지고 다른 창에서 저장한 내 내용을 불러옵니다. ${keep}`,
      overwriteAsk: '다른 창(또는 기기)에서 저장한 내 내용은 지워지고 지금 이 창의 내용으로 바뀝니다. 이 창의 내용으로 저장할까요?'
    };
  const who = latest.by ? `${latest.by} 선생님` : '다른 분';
  return {
    kind: 'other',
    head: `그사이 ${who}이 이 부서 계획을 먼저 저장했습니다${at}. 내가 쓴 내용은 아직 저장하지 않았습니다. ${who} 내용을 보고, 내 글을 복사해 둔 뒤 불러와 다시 쓰거나, 꼭 필요하면 내 내용으로 저장하세요.`,
    show: `${who} 내용 보기`,
    hide: `${who} 내용 접기`,
    reloadAsk: `지금 쓴 내용은 사라지고 ${who}이 저장한 내용을 불러옵니다. ${keep}`,
    overwriteAsk: `${who}이 저장한 내용은 지워지고 지금 내 내용으로 바뀝니다. 내 내용으로 저장할까요?`
  };
}

export async function readEntry(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'settings'>, monday: string, deptId: string): Promise<IWpEntry | undefined> {
  const d = wpDepts(data.settings).find((x) => x.id === deptId);
  const raw = await readJson<unknown>(graph, data.settingsLoc, entryRel(monday, deptId));
  return raw ? cleanEntry(raw, monday, deptId, d ? d.name : deptId) : undefined;
}

/** 부서 칸을 판(tag)과 함께 읽는다(저장할 때 덮어쓰기를 막으려고). tag가 없으면 아직 아무도 안 쓴 칸 */
export async function readEntryTagged(
  graph: Graph,
  data: Pick<IAppData, 'settingsLoc' | 'settings'>,
  monday: string,
  deptId: string
): Promise<{ entry: IWpEntry | undefined; tag: IJsonTag | undefined }> {
  const d = wpDepts(data.settings).find((x) => x.id === deptId);
  const r = await readJsonTagged<unknown>(graph, data.settingsLoc, entryRel(monday, deptId));
  return { entry: r.value ? cleanEntry(r.value, monday, deptId, d ? d.name : deptId) : undefined, tag: r.tag };
}

/** 판(tag)을 부서·주마다 따로 기억하는 열쇠(R1C-5: 부서·주가 바뀌어도 한 판을 같이 쓰다가 다른 부서 파일을 덮지 않게) */
export const wpTagKey = (monday: string, deptId: string): string => `${monday}/${deptId}`;

/**
 * 부서·주마다 읽을 때의 판을 기억한다. 저장은 그 부서·주의 판으로만 하고, 저장 결과도 그 부서·주 자리에만 넣는다.
 * known이 false면 아직 읽지 못한 칸(이때는 저장하지 않는다).
 */
export class WpTagBook {
  private tags: { [key: string]: IJsonTag | undefined } = {};
  private seen: { [key: string]: boolean } = {};
  public set(monday: string, deptId: string, tag: IJsonTag | undefined): void {
    const k = wpTagKey(monday, deptId);
    this.tags[k] = tag;
    this.seen[k] = true;
  }
  public get(monday: string, deptId: string): { known: boolean; tag: IJsonTag | undefined } {
    const k = wpTagKey(monday, deptId);
    return { known: !!this.seen[k], tag: this.tags[k] };
  }
  /** 다시 읽기 전: 그 칸의 판을 잊는다(읽는 동안 저장하지 않게) */
  public forget(monday: string, deptId: string): void {
    const k = wpTagKey(monday, deptId);
    delete this.tags[k];
    delete this.seen[k];
  }
}

/** 부서 하나의 크기(6칸 합계, 글자 수) */
export function entrySize(e: Pick<IWpEntry, 'days' | 'note'>): number {
  return e.days.concat(e.note).reduce((n, c) => n + (c.html || '').length, 0);
}

/** 저장할 수 있는 크기인지: 칸 하나 또는 합계가 너무 크면 그 까닭(한국어), 괜찮으면 undefined */
export function entryTooBig(e: Pick<IWpEntry, 'days' | 'note'>): string | undefined {
  if (e.days.concat(e.note).some((c) => (c.html || '').length > WP_MAX_CELL))
    return '한 칸의 그림이 너무 커서 저장하지 못했습니다. 그 칸의 그림 수를 줄이거나 작은 그림으로 바꿔 주세요.';
  if (entrySize(e) > WP_MAX_TOTAL) return '이 부서 계획 전체(그림 포함)가 너무 커서 저장하지 못했습니다. 그림 수를 줄이거나 작은 그림으로 바꿔 주세요.';
  return undefined;
}

/** 부서 계획을 요일별 글자로(충돌 때 '내 글 복사'·지난 내용 보기, R1U-5) */
export function entryAsText(e: Pick<IWpEntry, 'monday' | 'days' | 'note'>): string {
  return e.days
    .map((c, i) => ({ head: dayLabel(e.monday, i), text: (c.text || (c.html ? htmlToText(c.html) : '')).trim() }))
    .concat({ head: '비고', text: (e.note.text || (e.note.html ? htmlToText(e.note.html) : '')).trim() })
    .filter((x) => x.text)
    .map((x) => `[${x.head}]\n${x.text}`)
    .join('\n\n');
}

/** Word 파일이 열려 있어(잠김) 바꾸지 못한 오류인가(W-6) */
export function isFileLocked(e: unknown): boolean {
  const err = e as { status?: number; code?: string; message?: string };
  return !!err && (err.status === 423 || /resourceLocked|notAllowed.*lock|locked/i.test(`${err.code || ''} ${err.message || ''}`));
}

// ---------------------------------------------------------------- Word 저장 위치

export interface IWpFolder {
  driveId: string;
  /** 폴더 id(링크로 정했을 때·테스트) */
  folderId?: string;
  /** 드라이브 루트 기준 경로(기본 위치) */
  path?: string;
  /** 사람이 읽는 위치 */
  label: string;
}

/** Word를 넣을 맨 위 폴더(그 아래 학년도/월 폴더) */
export async function wordFolder(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'settings' | 'driveId'>): Promise<IWpFolder> {
  if (isTestEnv()) {
    // 테스트 주소: 설정 폴더(테스트) 안에만
    const loc = data.settingsLoc;
    return loc.folderId
      ? { driveId: loc.driveId, folderId: loc.folderId, path: undefined, label: `앱 설정(테스트) / ${WP_TEST_FOLDER}` }
      : { driveId: loc.driveId, path: `${loc.path}`, label: `앱 설정(테스트) / ${WP_TEST_FOLDER}` };
  }
  const url = (wpSettings(data.settings).folderUrl || '').trim();
  if (url) {
    const r = await graph.resolveShare(url);
    return { driveId: r.driveId, folderId: r.id, label: '관리자가 정한 폴더' };
  }
  return { driveId: data.driveId, path: WP_DEFAULT_PATH, label: WP_DEFAULT_PATH.split('/').slice(1).join(' / ') };
}

/** 테스트 주소에서는 맨 위 폴더 아래 '주간 업무 계획(테스트)'를 하나 더 둔다 */
function topRel(rel: string): string {
  return isTestEnv() ? `${WP_TEST_FOLDER}/${rel}` : rel;
}

export async function folderItem(graph: Graph, f: IWpFolder, rel: string): Promise<IDriveItem | undefined> {
  const r = topRel(rel);
  if (f.folderId) return graph.childAt(f.driveId, f.folderId, r);
  return graph.getItemByPath(f.driveId, `${f.path}/${r}`);
}

/**
 * 그 주 Word·PDF 올리기(같은 이름이면 바꿈). 파일이 Word에 열려 잠겨 있으면(423) 기다리며 다시 보내지 않고 바로 실패해
 * 화면이 "닫고 ‘Word만 다시 만들기’"를 곧바로 안내한다(W-6)
 */
export async function uploadWord(graph: Graph, f: IWpFolder, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
  const r = topRel(rel);
  if (f.folderId) return graph.uploadIn(f.driveId, f.folderId, r, data, 'replace', { noLockRetry: true });
  return graph.upload(f.driveId, `${f.path}/${r}`, data, 'replace', { noLockRetry: true });
}

/** 같은 폴더의 PDF(채널에는 고칠 수 없는 PDF 링크를 준다) */
export function weekPdfRelPath(monday: string): string {
  return weekRelPath(monday).replace(/\.docx$/i, '.pdf');
}

/** Word는 바꿨지만 알려야 할 것(PDF를 못 만들면 '이 주 PDF'가 고치기 전 내용을 엶, R8C-1) */
export function weekWordNotes(o: { stale: boolean; pdf: boolean; events: boolean }): string[] {
  const again = '잠시 뒤 ‘Word만 다시 만들기’를 눌러 주세요.';
  const notes: string[] = [];
  if (o.stale) notes.push(`만드는 동안 다른 부서가 계속 저장해서 Word가 가장 최신이 아닐 수 있습니다. ${again}`);
  if (!o.pdf) notes.push(`PDF는 만들지 못해, 전에 만든 PDF가 있으면 고치기 전 내용입니다. ${again}`);
  if (!o.events) notes.push(`학사일정을 읽지 못해 Word에 학사일정 줄이 빠졌을 수 있습니다. ${again}`);
  return notes;
}

/** 그 주 Word를 PDF로 바꿔 같은 폴더에 저장(Word가 없으면 undefined) */
export async function makeWeekPdf(graph: Graph, f: IWpFolder, monday: string, word?: IDriveItem): Promise<IDriveItem | undefined> {
  const w = word || (await folderItem(graph, f, weekRelPath(monday)));
  if (!w) return undefined;
  const pdf = await graph.call<ArrayBuffer>('GET', `/drives/${f.driveId}/items/${w.id}/content?format=pdf`, undefined, undefined, undefined, true);
  if (!pdf || !pdf.byteLength) throw new Error('PDF로 바꾸지 못했습니다.');
  return uploadWord(graph, f, weekPdfRelPath(monday), pdf);
}

/** 채널 글에 붙일 파일: 그 주 폴더의 '첨부' 폴더에(같은 이름이면 새 이름으로) */
export async function uploadWeekAttachment(graph: Graph, f: IWpFolder, monday: string, name: string, data: ArrayBuffer): Promise<IDriveItem> {
  const safe = name.replace(/[\\/:*?"<>|#%]/g, '_').trim() || '첨부파일';
  const dir = weekRelPath(monday).split('/').slice(0, -1).join('/');
  const r = topRel(`${dir}/첨부/${safe}`);
  if (f.folderId) return graph.uploadIn(f.driveId, f.folderId, r, data, 'rename');
  return graph.upload(f.driveId, `${f.path}/${r}`, data, 'rename');
}

/** 사람에게 보일 저장 위치 */
export function wordPathText(f: IWpFolder, monday: string): string {
  return `${f.label} / ${weekRelPath(monday).split('/').join(' / ')}`;
}

// ---------------------------------------------------------------- 통합 표(화면·Word·API가 같은 순서)

export interface IWpRowItem {
  deptId: string;
  tag: string;
  html: string;
  text: string;
}

/** 요일별 줄: 부서 순서대로 내용 있는 부서만 */
export function combinedRows(depts: IWpDept[], entries: { [id: string]: IWpEntry }): { days: IWpRowItem[][]; note: IWpRowItem[] } {
  const on = depts.filter((d) => !d.off || !entryEmpty(entries[d.id]));
  // 설정에 없는 부서 파일(부서를 지운 뒤)도 끝에 보인다
  Object.keys(entries).forEach((id) => {
    if (!on.some((d) => d.id === id)) on.push({ id, name: entries[id].deptName, tag: entries[id].deptName.replace(/부$/, ''), icon: '', off: false, heads: [], writers: [] });
  });
  const pick = (get: (e: IWpEntry) => IWpCell): IWpRowItem[] =>
    on
      .map((d) => {
        const e = entries[d.id];
        const c = e ? get(e) : undefined;
        return c && !htmlEmpty(c.html) ? { deptId: d.id, tag: d.tag, html: c.html, text: c.text || htmlToText(c.html) } : undefined;
      })
      .filter((x): x is IWpRowItem => !!x);
  return { days: [0, 1, 2, 3, 4].map((i) => pick((e) => e.days[i])), note: pick((e) => e.note) };
}

/** 마감이 지났는데 안 쓴 부서(켠 부서) */
export function missingDepts(s: IAppSettings, monday: string, entries: { [id: string]: IWpEntry }, now: Date = new Date()): IWpDept[] {
  if (now.getTime() < deadlineOf(s, monday).getTime()) return [];
  return wpDepts(s).filter((d) => !d.off && entryEmpty(entries[d.id]));
}

/** 다듬는 방향: 추가 요청이 없으면 짧고 분명하게, 있으면 그 요청을 먼저 따르게 */
function copilotAim(request?: string): string {
  const base = '일정(날짜·시각)·이름·숫자·장소는 바꾸거나 빼지 말고, 항목은 줄마다 "- "로 시작하세요. ';
  if (!request || !request.trim()) return `교직원 회의에서 보여 줄 수 있게 문장을 짧고 분명하게 다듬어 주세요. 새 일정이나 내용을 만들지 마세요. ${base}`;
  // 웹 검색을 끄고 묻기 때문에(isWebEnabled: false) 근거·수치를 찾아 보충할 수 없다: 지어내지 않게 막는다(W-10)
  return (
    '아래 "추가 요청"을 가장 먼저 따라 다듬어 주세요. 요청에 따라 문체를 바꿔도 됩니다. ' +
    `${base}원문에 없는 사실·수치·근거·출처는 새로 만들어 넣지 마세요. `
  );
}

function copilotRequest(request?: string): string {
  return request && request.trim() ? `\n추가 요청: ${request.trim().slice(0, 500)}` : '';
}

/** 추가 요청 예시(누르면 칸에 들어간다) */
export const COPILOT_EXAMPLES = ['과학자처럼 써 줘', '항목을 보기 좋게 나눠 줘', '더 짧게 줄여 줘', '공손한 말투로 바꿔 줘'];

/** Copilot 오류를 원인별로(라이선스·동의·팝업 막힘·권한) 알기 쉬운 말로(W-11) */
export function copilotErrorText(e: unknown): string {
  const err = (e || {}) as { status?: number; message?: string; errorCode?: string; code?: string; name?: string };
  const m = err.message || String(e);
  const code = `${err.errorCode || ''} ${err.code || ''} ${err.name || ''}`;
  const all = `${code} ${m}`;
  if (/popup_window_error|empty_window_error|popup.*block|팝업/i.test(all))
    return 'Copilot 권한을 받는 창(팝업)이 막혔습니다. 브라우저 주소창 오른쪽에서 팝업을 허용한 뒤 다시 눌러 주세요.';
  if (/user_cancelled/i.test(all)) return 'Copilot 권한 동의 창을 닫았습니다. 다시 눌러 동의해 주세요.';
  if (/interaction_in_progress/i.test(all)) return '다른 로그인 창이 열려 있습니다. 그 창을 마친 뒤 다시 눌러 주세요.';
  if (/consent|AADSTS65001|AADSTS90094|AADSTS90008|interaction_required/i.test(all))
    return 'Copilot을 쓰려면 권한 동의가 필요합니다. 동의 창이 뜨면 동의해 주세요. 관리자 동의가 필요한 학교 설정이면 관리자에게 알려 주세요.';
  if (/license|라이선스/i.test(m)) return 'Copilot을 쓸 수 없습니다. Microsoft 365 Copilot 라이선스가 있는 계정만 쓸 수 있습니다.';
  if (err.status === 401) return '로그인이 만료되었습니다. 앱을 닫았다 다시 열거나 다시 로그인한 뒤 해 주세요.';
  if (err.status === 403 || /Forbidden/i.test(m))
    return 'Copilot을 쓸 권한이 없습니다. Copilot 라이선스가 없거나, 이 화면(SharePoint 페이지)에서는 Copilot 권한을 받을 수 없을 수 있습니다. Teams 앱이나 웹 버전에서 다시 해 보세요.';
  if (err.status === 429 || err.status === 503) return 'Copilot 요청이 많아 잠시 쉬어 가라고 합니다. 1~2분 뒤 다시 해 주세요.';
  return `Copilot 요청에 실패했습니다.${m && /[가-힣]/.test(m) && m.length < 140 ? ` (${m})` : err.status ? ` (오류 ${err.status})` : ''}`;
}

/** Copilot에 보낼 부탁(요일 머리표를 지키게) */
export function copilotPrompt(e: IWpEntry, request?: string): string {
  const parts = WP_DAYS.map((d, i) => `[${d}]\n${e.days[i].text || ''}`).concat(`[비고]\n${e.note.text || ''}`);
  return (
    `다음은 고등학교 ${e.deptName}의 주간 업무 계획입니다. ${copilotAim(request)}` +
    '반드시 [월] [화] [수] [목] [금] [비고] 머리표를 이 순서대로 그대로 두고, 내용이 없는 요일은 머리표만 남기세요. 다른 설명은 붙이지 마세요.' +
    copilotRequest(request) +
    `\n\n${parts.join('\n\n')}`
  );
}

/** 요일 칸 하나만 Copilot으로 다듬기 */
export function copilotDayPrompt(deptName: string, day: string, text: string, request?: string): string {
  return (
    `다음은 고등학교 ${deptName}의 주간 업무 계획 중 ${day} 칸입니다. ${copilotAim(request)}` +
    '다듬은 글만 쓰고 다른 설명은 붙이지 마세요.' +
    copilotRequest(request) +
    `\n\n${text}`
  );
}

/** Copilot 한 칸 답 정리(인용 표시·굵게 표시·앞뒤 따옴표 빼기) */
export function cleanCopilotText(answer: string): string {
  return String(answer || '')
    .replace(/\[\^?\d+\^?\]/g, '')
    .replace(/\*\*/g, '')
    .replace(/^\s*```[a-z]*\s*|\s*```\s*$/g, '')
    .trim();
}

/** Copilot 답 → 요일별 글. 머리표를 못 찾으면 undefined */
export function parseCopilot(answer: string): string[] | undefined {
  const clean = String(answer || '')
    .replace(/\[\^?\d+\^?\]/g, '')
    .replace(/\*\*/g, '');
  const keys = WP_DAYS.concat('비고');
  const out: string[] = [];
  let from = 0;
  const at: number[] = [];
  for (const k of keys) {
    const i = clean.indexOf(`[${k}]`, from);
    if (i < 0) return undefined;
    at.push(i);
    from = i + k.length + 2;
  }
  at.forEach((i, n) => out.push(clean.slice(i + keys[n].length + 2, n + 1 < at.length ? at[n + 1] : undefined).trim()));
  return out;
}
