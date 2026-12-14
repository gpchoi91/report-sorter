/**
 * 주간 업무 계획(1.x): 부서 부장·담당자가 월~금·비고를 쓰고, 모든 선생님이 통합 표·부서별·요일별·발표 모드로 본다.
 *
 * 저장
 *  - 부서별 내용: 앱 설정 폴더 '주간 업무 계획/{월요일}/{부서 id}.json' (부서마다 따로라 동시에 써도 서로 덮지 않는다)
 *  - Word: 저장할 때마다 그 주의 모든 부서 내용을 예전 통합 표 모양으로 만들어 바꿔 끼운다
 *    기본 위치: 사이트 문서 '00. DJ, Home/01. DJ/01. 교무기획부/주간 업무 계획/{학년도}/{월 폴더}/(MMDD-MMDD)주간 업무 계획.docx'
 *    관리자가 폴더 링크로 바꿀 수 있다. 테스트 주소는 설정 폴더 안 '주간 업무 계획(테스트)'에만 쓴다(진짜 교무기획부 폴더를 건드리지 않음)
 *  - 작성: 부서 공간의 부서 관리자(부장) + 관리자가 부서마다 지정한 담당자 + 앱 관리자
 */
import { Graph, IDriveItem, isStatus } from './graph';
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
  at?: string;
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

/** 그 주의 부서별 내용(켠 부서 순서). 쓰지 않은 부서는 빠진다 */
export async function loadWeek(graph: Graph, data: Pick<IAppData, 'settingsLoc' | 'settings'>, monday: string): Promise<{ [deptId: string]: IWpEntry }> {
  const depts = wpDepts(data.settings);
  const files = await listRel(graph, data.settingsLoc, `${WP_FOLDER}/${monday}`).catch((e) => {
    if (isStatus(e, 404)) return [] as IDriveItem[];
    throw e;
  });
  const out: { [id: string]: IWpEntry } = {};
  await Promise.all(
    files
      .filter((f) => /\.json$/i.test(f.name))
      .map(async (f) => {
        const id = f.name.replace(/\.json$/i, '');
        const d = depts.find((x) => x.id === id);
        const raw = await readJson<unknown>(graph, data.settingsLoc, entryRel(monday, id)).catch(() => undefined);
        if (raw) out[id] = cleanEntry(raw, monday, id, d ? d.name : id);
      })
  );
  return out;
}

/** 내용이 있는 주(월요일) 목록, 최근 주 먼저 */
export async function listWeeks(graph: Graph, loc: IStoreLocation): Promise<string[]> {
  const items = await listRel(graph, loc, WP_FOLDER).catch(() => [] as IDriveItem[]);
  return items
    .map((i) => i.name)
    .filter((n) => /^\d{4}-\d{2}-\d{2}$/.test(n) && validIso(n))
    .sort()
    .reverse();
}

/** 통째로 저장(읽은 뒤 누가 바꿨는지 보지 않음). 화면 저장은 saveEntryIf를 쓴다 */
export async function saveEntry(graph: Graph, loc: IStoreLocation, e: IWpEntry): Promise<void> {
  await writeJson(graph, loc, entryRel(e.monday, e.deptId), e);
}

/**
 * 읽을 때의 판(tag)일 때만 저장한다(tag가 없으면 아직 아무도 안 쓴 부서일 때만).
 * 그사이 같은 부서를 다른 분(또는 다른 기기)이 저장했으면 StoreConflictError: 앞 사람 내용을 덮지 않는다. 새 판을 돌려준다.
 */
export async function saveEntryIf(graph: Graph, loc: IStoreLocation, e: IWpEntry, tag: IJsonTag | undefined): Promise<IJsonTag> {
  return writeJsonIf(graph, loc, entryRel(e.monday, e.deptId), e, tag);
}

/**
 * 그 주 내용의 지문(부서마다 저장 시각). Word를 만든 사이에 다른 부서가 저장했는지 견줄 때 쓴다.
 * 부서마다 파일이 따로라 서로의 칸을 덮어쓰지는 않지만, 거의 같은 때 저장하면 먼저 만든 Word가 나중 것을 덮을 수 있어 다시 만든다.
 */
export function weekStamp(entries: { [deptId: string]: IWpEntry }): string {
  return Object.keys(entries)
    .sort()
    .map((k) => `${k}@${entries[k].at || ''}`)
    .join('|');
}

/** 다시 읽은 그 주 내용에 방금 저장한 내 부서 것을 맞춘다(목록이 아직 옛것이면 내 것을 씀) */
export function withMine(all: { [deptId: string]: IWpEntry }, mine: IWpEntry): { [deptId: string]: IWpEntry } {
  const cur = all[mine.deptId];
  const out = { ...all };
  if (!cur || (cur.at || '') < (mine.at || '')) out[mine.deptId] = mine;
  return out;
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

export async function uploadWord(graph: Graph, f: IWpFolder, rel: string, data: ArrayBuffer): Promise<IDriveItem> {
  const r = topRel(rel);
  if (f.folderId) return graph.uploadIn(f.driveId, f.folderId, r, data, 'replace');
  return graph.upload(f.driveId, `${f.path}/${r}`, data, 'replace');
}

/** 같은 폴더의 PDF(채널에는 고칠 수 없는 PDF 링크를 준다) */
export function weekPdfRelPath(monday: string): string {
  return weekRelPath(monday).replace(/\.docx$/i, '.pdf');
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
  return (
    '아래 "추가 요청"을 가장 먼저 따라 다듬어 주세요. 요청에 따라 문체를 바꾸거나 내용을 보충해도 됩니다. ' +
    `${base}근거·자료로 내용을 보충할 때는 확실한 것만 쓰고, 그 출처(기관·문서 이름)를 괄호에 함께 적어 주세요. `
  );
}

function copilotRequest(request?: string): string {
  return request && request.trim() ? `\n추가 요청: ${request.trim().slice(0, 500)}` : '';
}

/** 추가 요청 예시(누르면 칸에 들어간다) */
export const COPILOT_EXAMPLES = ['과학자처럼 써 줘', '작성한 글에 근거를 찾아서 내용을 보충해 줘', '더 짧게 줄여 줘', '공손한 말투로 바꿔 줘'];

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
