/**
 * '오늘 한눈에' 아침 채팅: 신청한 선생님께 평일 아침(수업변경 알림 흐름, 07:30) 오늘 수업·바뀐 수업·급식·당번·학사일정을 보낸다.
 *  - 신청: 앱 설정 폴더 '오늘 한눈에 채팅/{이메일}.json' = { email, name, parts, at }
 *  - 보낼 글: '수업변경 알림' 목록에 Title '한눈에|이메일|날짜'로 미리 적어 둔다(앞으로 평일 5일치).
 *    하루 처음 앱을 연 사람이 모두의 것을 새로 맞추고, 수업 변경 안내·당번 저장 때 그날 것을 다시 맞춘다.
 */
import { DEFAULT_CONFIG, IAppConfig, IAppData } from './config';
import { Graph, IDriveItem } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { REMIND_COLUMNS, REMIND_LIST } from './classChange';
import { htmlToText, myRow, noticeLines, slotsOn } from './today';
import { loadSchedule } from './scheduleSource';
import { DutyStore, dayLabel, dutiesOf, slotDesc } from './duty';
import { hasNeis, loadMeals } from './neis';
import { IStoredCal, hasCalendar, loadCalendarEvents, storedCalLoader } from './schoolCal';
import { offDayOf } from './holidays';
import { isoDate } from './dates';
import { pool } from './circular';

export type DigestPart = 'classes' | 'changes' | 'meal' | 'duty' | 'events';

export const DIGEST_PARTS: { key: DigestPart; label: string; need?: 'neis' | 'duty' | 'cal' }[] = [
  { key: 'classes', label: '📚 오늘 내 수업' },
  { key: 'changes', label: '📅 바뀐 수업' },
  { key: 'duty', label: '🧹 내 당번', need: 'duty' },
  { key: 'events', label: '🏫 그날 학사일정', need: 'cal' },
  { key: 'meal', label: '🍚 오늘 급식(중식·석식)', need: 'neis' }
];

export interface IDigestSub {
  email: string;
  name: string;
  parts: DigestPart[];
  at: string;
}

const DIR = '오늘 한눈에 채팅';
const LOCK = `${DIR}/_새로 고침.json`;
const PREFIX = '한눈에|';
/** 앞으로 며칠(평일) 것을 미리 적어 둘지 */
const AHEAD = 5;

const fileOf = (email: string): string => `${DIR}/${email.toLowerCase().replace(/[\\/:*?"<>|#%]/g, '_')}.json`;
export const digestTitle = (email: string, date: string): string => `${PREFIX}${email.toLowerCase()}|${date}`;
export const isDigestTitle = (t: string | undefined): boolean => (t || '').indexOf(PREFIX) === 0;

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// ------------------------------------------------ 신청

export async function readSub(graph: Graph, loc: IStoreLocation, email: string): Promise<IDigestSub | undefined> {
  return readJson<IDigestSub>(graph, loc, fileOf(email));
}

export async function saveSub(graph: Graph, loc: IStoreLocation, sub: IDigestSub): Promise<void> {
  await writeJson(graph, loc, fileOf(sub.email), sub);
}

export async function removeSub(graph: Graph, loc: IStoreLocation, email: string): Promise<void> {
  if (loc.folderId) await graph.deleteAt(loc.driveId, loc.folderId, fileOf(email));
  else {
    const it = await graph.getItemByPath(loc.driveId, `${loc.path}/${fileOf(email)}`);
    if (it) await graph.call('DELETE', `/drives/${loc.driveId}/items/${it.id}`);
  }
}

async function allSubs(graph: Graph, loc: IStoreLocation): Promise<IDigestSub[]> {
  const dir: IDriveItem | undefined = loc.folderId ? await graph.childAt(loc.driveId, loc.folderId, DIR) : await graph.getItemByPath(loc.driveId, `${loc.path}/${DIR}`);
  if (!dir) return [];
  const kids = (await graph.listChildren(loc.driveId, dir.id)).filter((k) => !k.folder && /\.json$/.test(k.name) && k.name.charAt(0) !== '_');
  const subs = await pool(kids, 6, async (k) => {
    try {
      const buf = await graph.downloadItem(k, loc.driveId);
      return (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as IDigestSub;
    } catch {
      return undefined;
    }
  });
  return subs.filter((s): s is IDigestSub => !!s && !!s.email && Array.isArray(s.parts));
}

// ------------------------------------------------ 보낼 날

function addDays(iso: string, n: number): string {
  const d = new Date(`${iso}T00:00:00`);
  d.setDate(d.getDate() + n);
  return isoDate(d);
}

/** 07:20 전이면 오늘부터, 지나면 내일부터 평일 n일(공휴일 빼고) */
export function digestDates(now: Date, n: number = AHEAD): string[] {
  const out: string[] = [];
  let d = isoDate(now);
  if (now.getHours() * 60 + now.getMinutes() >= 7 * 60 + 20) d = addDays(d, 1);
  for (let i = 0; out.length < n && i < 30; i++, d = addDays(d, 1)) {
    const w = new Date(`${d}T00:00:00`).getDay();
    if (w === 0 || w === 6 || offDayOf(d)) continue;
    out.push(d);
  }
  return out;
}

// ------------------------------------------------ 글 만들기

export interface IDigestDay {
  classes?: string[];
  changes?: string[];
  meal?: string[];
  duty?: string[];
  events?: string[];
}

export function digestHtml(date: string, parts: DigestPart[], v: IDigestDay, link?: string): string {
  const has = (p: DigestPart): boolean => parts.indexOf(p) >= 0;
  const block = (title: string, lines: string[] | undefined, empty: string): string =>
    `<b>${title}</b><br>${lines && lines.length ? lines.map((l) => `· ${esc(l)}<br>`).join('') : `<span style="color:#888">${esc(empty)}</span><br>`}`;
  const out: string[] = [`<b>📌 오늘 한눈에 · ${esc(dayLabel(date))}</b><br><br>`];
  if (has('classes')) out.push(block('📚 내 수업', v.classes, '수업이 없습니다.'));
  if (has('changes')) out.push(block('📅 바뀐 수업', v.changes, '아직 알려진 변경이 없습니다(나중에 생기면 따로 알림이 갑니다).'));
  if (has('duty')) out.push(block('🧹 내 당번', v.duty, '당번이 없습니다.'));
  if (has('events')) out.push(block('🏫 학사일정', v.events, '학사일정이 없습니다.'));
  if (has('meal')) out.push(block('🍚 급식', v.meal, '급식 정보가 없습니다.'));
  if (link) out.push(`<br>👉 <a href="${esc(link)}">편의 기능에서 오늘 한눈에 보기</a><br>`);
  out.push('<br><i style="color:#888">※ 신청하신 오늘 한눈에 아침 채팅입니다. 그만 받거나 받을 내용을 바꾸려면 편의 기능 처음 화면의 ‘오늘 한눈에 채팅’ 단추를 누르세요.</i>');
  return out.join('');
}

// ------------------------------------------------ 목록에 맞추기

interface IListItem {
  id: string;
  fields: { Title?: string; NotifyDate?: string; ToEmail?: string; Message?: string; Sent?: boolean };
}

export interface IDigestEnv {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  appLink?: string;
  /** 'today' 기능 링크 */
  link?: string;
}

async function remindList(env: IDigestEnv): Promise<{ siteId: string; listId: string }> {
  const siteId = await env.graph.getSiteId(env.config.siteUrl);
  const name = env.config.remindListName || DEFAULT_CONFIG.remindListName || REMIND_LIST;
  let l = await env.graph.getList(siteId, name);
  if (!l) l = await env.graph.createList(siteId, name, REMIND_COLUMNS);
  return { siteId, listId: l.id };
}

async function itemsOn(env: IDigestEnv, siteId: string, listId: string, date: string): Promise<IListItem[]> {
  const r = await env.graph.call<{ value: IListItem[] }>(
    'GET',
    `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail,Message,Sent)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
    undefined,
    { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
  );
  return r.value;
}

/**
 * 신청한 분들의 아침 채팅을 목록에 맞춘다(없으면 넣고, 바뀌었으면 고치고, 그만둔 분 것은 지움). 이미 보낸 것은 건드리지 않는다.
 * emails를 주면 그분들만, dates를 주면 그날들만.
 */
export async function refreshDigests(env: IDigestEnv, opt: { emails?: string[]; dates?: string[] } = {}): Promise<{ added: number; updated: number; removed: number }> {
  const { graph, config, data } = env;
  const loc = data.settingsLoc;
  const only = opt.emails ? opt.emails.map((e) => e.toLowerCase()) : undefined;
  const subs = (await allSubs(graph, loc)).filter((s) => !only || only.indexOf(s.email.toLowerCase()) >= 0);
  const cut = digestDates(new Date(), 1)[0] || isoDate(new Date());
  const dates = (opt.dates || digestDates(new Date())).filter((d) => d >= cut);
  const res = { added: 0, updated: 0, removed: 0 };
  if (!dates.length) return res;
  const need = (p: DigestPart): boolean => subs.some((s) => s.parts.indexOf(p) >= 0);
  const neis = data.settings.neis;
  const useNeis = hasNeis(neis);
  const schedule = need('classes') ? await loadSchedule(graph, config, data).catch(() => undefined) : undefined;
  const book = need('duty') ? await new DutyStore(graph, loc).load().catch(() => undefined) : undefined;
  const events =
    hasCalendar(neis, data.settings.schoolCal) && (need('events') || useNeis)
      ? await loadCalendarEvents(neis, data.settings.schoolCal, dates[0], dates[dates.length - 1], storedCalLoader((rel) => readJson<IStoredCal>(graph, loc, rel), data.settings.schoolCal && data.settings.schoolCal.file))
          .then((r) => r.ev)
          .catch(() => undefined)
      : undefined;
  const { siteId, listId } = await remindList(env);

  for (const date of dates) {
    // NEIS 휴업일이면 보내지 않는다
    if (events && events[date] && events[date].off) continue;
    const items = await itemsOn(env, siteId, listId, date);
    const meals = useNeis && need('meal') ? await loadMeals(neis!, date).catch(() => undefined) : undefined;
    const day = new Date(`${date}T00:00:00`).getDay() - 1;
    const mine = new Map<string, IListItem>();
    items.filter((x) => isDigestTitle(x.fields.Title)).forEach((x) => mine.set(x.fields.Title as string, x));
    const changesFor = (email: string): string[] => {
      const out: string[] = [];
      items
        .filter((x) => (x.fields.ToEmail || '').toLowerCase() === email && !isDigestTitle(x.fields.Title) && (x.fields.Title || '').indexOf('당번') !== 0 && (x.fields.Title || '').indexOf('감독') !== 0)
        .forEach((x) => noticeLines(htmlToText(x.fields.Message || '')).forEach((l) => out.indexOf(l) < 0 && out.push(l)));
      return out;
    };
    const keep: string[] = [];
    for (const s of subs) {
      const email = s.email.toLowerCase();
      const title = digestTitle(email, date);
      keep.push(title);
      const v: IDigestDay = {};
      if (schedule) {
        const row = myRow(schedule.teacher, s.name);
        v.classes = row ? slotsOn(row, day).map((x) => `${x.period}교시 ${x.text.replace(/\s*\n\s*/g, ' ')}`) : undefined;
      }
      v.changes = changesFor(email);
      if (meals) v.meal = meals.filter((m) => m.kind !== '조식').map((m) => `${m.kind}: ${m.dishes.join(', ')}`);
      if (book) v.duty = dutiesOf(book.days, s.name, date).filter((d) => d.date === date).map((d) => {
        const desc = slotDesc(data.settings, d.kind, d.slot);
        return `${d.kind.short} ${d.slot}${desc ? ` (${desc})` : ''}`;
      });
      if (events && events[date]) v.events = events[date].name.split(', ');
      const html = digestHtml(date, s.parts, v, env.link);
      const cur = mine.get(title);
      if (cur) {
        if (!cur.fields.Sent && cur.fields.Message !== html) {
          await graph.call('PATCH', `/sites/${siteId}/lists/${listId}/items/${cur.id}/fields`, { Message: html });
          res.updated++;
        }
      } else {
        await graph.addListItem(siteId, listId, { Title: title, NotifyDate: date, ToEmail: s.email, Message: html, Sent: false, Sender: '오늘 한눈에' });
        res.added++;
      }
    }
    // 그만둔 분(이번에 맞춘 범위 안)의 아직 안 간 것은 지운다
    for (const [title, it] of Array.from(mine.entries())) {
      if (keep.indexOf(title) >= 0 || it.fields.Sent) continue;
      const email = title.slice(PREFIX.length).split('|')[0];
      if (only && only.indexOf(email) < 0) continue;
      await graph.call('DELETE', `/sites/${siteId}/lists/${listId}/items/${it.id}`);
      res.removed++;
    }
  }
  return res;
}

/** 앱을 열 때: 오늘 아직 아무도 맞추지 않았으면 모두의 것을 맞춘다(뒤에서 조용히) */
export async function dailyDigestRefresh(env: IDigestEnv): Promise<void> {
  const loc = env.data.settingsLoc;
  const today = isoDate(new Date());
  const lock = await readJson<{ day: string; at: string }>(env.graph, loc, LOCK).catch(() => undefined);
  if (lock && lock.day === today) return;
  await writeJson(env.graph, loc, LOCK, { day: today, at: new Date().toISOString() });
  await refreshDigests(env);
}
