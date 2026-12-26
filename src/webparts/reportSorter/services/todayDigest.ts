/**
 * '오늘 한눈에' 아침 채팅: 신청한 선생님께 평일 아침(예약 알림 흐름, 07:30) 오늘 수업·바뀐 수업·급식·당번·학사일정을 보낸다.
 *  - 신청: 앱 설정 폴더 '오늘 한눈에 채팅/{이메일}.json' = { email, name, parts, at }
 *  - 보낼 글: '예약 알림' 목록에 Title '한눈에|이메일|날짜'로 미리 적어 둔다(앞으로 평일 5일치).
 *    하루 처음 앱을 연 사람이 모두의 것을 새로 맞추고, 수업 변경 안내·당번 저장 때 그날 것을 다시 맞춘다.
 */
import { IAppConfig, IAppData } from './config';
import { Graph, IDriveItem, getAllPages } from './graph';
import { IStoreLocation, readJson, writeJson } from './store';
import { openRemindList } from './remindList';
import { htmlToText, myDutiesView, myRowView, noticeLines, slotsOn } from './today';
import { loadSchedule } from './scheduleSource';
import { DutyStore, dayLabel, rosterNames, slotDesc } from './duty';
import { HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, HOMONYM_TAG, appTeacherNames, homonymLinks, resolveMyName } from './names';
import { hasNeis, loadMeals } from './neis';
import { IStoredCal, hasCalendar, loadCalendarEvents, splitEventNames, storedCalLoader } from './schoolCal';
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

/** 신청 목록. failed = 읽다 일시 오류가 난 파일 수(이때는 '그만둔 분' 판단을 하지 않는다). 깨진 JSON은 그 신청만 건너뜀 */
async function allSubs(graph: Graph, loc: IStoreLocation): Promise<{ subs: IDigestSub[]; failed: number }> {
  const dir: IDriveItem | undefined = loc.folderId ? await graph.childAt(loc.driveId, loc.folderId, DIR) : await graph.getItemByPath(loc.driveId, `${loc.path}/${DIR}`);
  if (!dir) return { subs: [], failed: 0 };
  const kids = (await graph.listChildren(loc.driveId, dir.id)).filter((k) => !k.folder && /\.json$/.test(k.name) && k.name.charAt(0) !== '_');
  let failed = 0;
  const subs = await pool(kids, 6, async (k) => {
    let buf: unknown;
    try {
      buf = await graph.downloadItem(k, loc.driveId);
    } catch {
      failed++;
      return undefined;
    }
    try {
      return (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as IDigestSub;
    } catch {
      return undefined;
    }
  });
  return { subs: subs.filter((s): s is IDigestSub => !!s && !!s.email && Array.isArray(s.parts)), failed };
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

/** failed = 이번에 읽지 못한 칸('없음'이 아니라 '불러오지 못함'으로 적는다) */
export function digestHtml(date: string, parts: DigestPart[], v: IDigestDay, link?: string, failed: DigestPart[] = []): string {
  const has = (p: DigestPart): boolean => parts.indexOf(p) >= 0;
  const block = (p: DigestPart, title: string, lines: string[] | undefined, empty: string): string =>
    `<b>${title}</b><br>${
      lines && lines.length
        ? lines.map((l) => `· ${esc(l)}<br>`).join('')
        : `<span style="color:#888">${esc(failed.indexOf(p) >= 0 ? '불러오지 못했습니다. 앱의 오늘 한눈에서 확인해 주세요.' : empty)}</span><br>`
    }`;
  const out: string[] = [`<b>📌 오늘 한눈에 · ${esc(dayLabel(date))}</b><br><br>`];
  if (has('classes')) out.push(block('classes', '📚 내 수업', v.classes, '수업이 없습니다.'));
  if (has('changes')) out.push(block('changes', '📅 바뀐 수업', v.changes, '아직 알려진 변경이 없습니다(나중에 생기면 따로 알림이 갑니다).'));
  if (has('duty')) out.push(block('duty', '🧹 내 당번', v.duty, '당번이 없습니다.'));
  if (has('events')) out.push(block('events', '🏫 학사일정', v.events, '학사일정이 없습니다.'));
  if (has('meal')) out.push(block('meal', '🍚 급식', v.meal, '급식 정보가 없습니다.'));
  if (link) out.push(`<br>👉 <a href="${esc(link)}">편의 기능에서 오늘 한눈에 보기</a><br>`);
  out.push('<br><i style="color:#888">※ 신청하신 오늘 한눈에 아침 채팅입니다. 그만 받거나 받을 내용을 바꾸려면 편의 기능 처음 화면 ‘⚙️ 내 설정’의 ‘오늘 한눈에 아침 채팅’에서 바꿔 주세요.</i>');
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
  const l = await openRemindList(env.graph, siteId, env.config);
  return { siteId, listId: l.id };
}

async function itemsOn(env: IDigestEnv, siteId: string, listId: string, date: string): Promise<IListItem[]> {
  const r = await getAllPages<IListItem>(
    env.graph,
    `/sites/${siteId}/lists/${listId}/items?$expand=fields($select=Title,NotifyDate,ToEmail,Message,Sent)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
    { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
  );
  return r.value;
}

/**
 * 신청한 분들의 아침 채팅을 목록에 맞춘다(없으면 넣고, 바뀌었으면 고치고, 그만둔 분 것은 지움). 이미 보낸 것은 건드리지 않는다.
 * emails를 주면 그분들만, dates를 주면 그날들만.
 */
/** 이 창 안에서 갱신이 겹치지 않게 차례로(신청 직후 갱신 + 하루 첫 갱신이 동시에 도는 일 방지) */
let queue: Promise<unknown> = Promise.resolve();

export function refreshDigests(env: IDigestEnv, opt: { emails?: string[]; dates?: string[] } = {}): Promise<{ added: number; updated: number; removed: number; calUnread?: boolean }> {
  const run = queue.then(() => refreshNow(env, opt));
  queue = run.catch(() => undefined);
  return run;
}

/** 같은 Title(같은 사람·같은 날)이 둘 이상이면 하나만 남긴다(다른 기기에서 동시에 갱신한 경우). 이미 보낸 것이 있으면 그것을 남김 */
async function dedupe(env: IDigestEnv, siteId: string, listId: string, date: string): Promise<number> {
  const items = (await itemsOn(env, siteId, listId, date)).filter((x) => isDigestTitle(x.fields.Title));
  const byTitle = new Map<string, IListItem[]>();
  items.forEach((x) => byTitle.set(x.fields.Title as string, (byTitle.get(x.fields.Title as string) || []).concat(x)));
  let n = 0;
  for (const list of Array.from(byTitle.values())) {
    if (list.length < 2) continue;
    // 남길 것: 보낸 것 우선, 그다음 먼저 만든 것(id가 작은 것). 어느 기기에서 돌아도 같은 것을 고른다
    const sorted = list.slice().sort((a, b) => (a.fields.Sent === b.fields.Sent ? Number(a.id) - Number(b.id) || (a.id < b.id ? -1 : 1) : a.fields.Sent ? -1 : 1));
    for (const it of sorted.slice(1)) {
      if (it.fields.Sent) continue;
      // 다른 기기가 먼저 지웠으면(404) 그냥 넘어간다
      await env.graph.call('DELETE', `/sites/${siteId}/lists/${listId}/items/${it.id}`).then(() => n++, () => undefined);
    }
  }
  return n;
}

async function refreshNow(env: IDigestEnv, opt: { emails?: string[]; dates?: string[] }): Promise<{ added: number; updated: number; removed: number; calUnread?: boolean }> {
  const { graph, config, data } = env;
  const loc = data.settingsLoc;
  const only = opt.emails ? opt.emails.map((e) => e.toLowerCase()) : undefined;
  const all = await allSubs(graph, loc);
  const subs = all.subs.filter((s) => !only || only.indexOf(s.email.toLowerCase()) >= 0);
  const cut = digestDates(new Date(), 1)[0] || isoDate(new Date());
  const dates = (opt.dates || digestDates(new Date())).filter((d) => d >= cut);
  const res: { added: number; updated: number; removed: number; calUnread?: boolean } = { added: 0, updated: 0, removed: 0 };
  if (!dates.length) return res;
  const need = (p: DigestPart): boolean => subs.some((s) => s.parts.indexOf(p) >= 0);
  const neis = data.settings.neis;
  const useNeis = hasNeis(neis);
  // 읽지 못한 칸(일시 오류)은 '없음'과 구분한다: 이미 적어 둔 글은 그대로 두고, 새 글에는 '불러오지 못함'
  const failed: DigestPart[] = [];
  const fail = (p: DigestPart): undefined => {
    if (failed.indexOf(p) < 0) failed.push(p);
    return undefined;
  };
  const schedule = need('classes') ? await loadSchedule(graph, config, data).catch(() => fail('classes')) : undefined;
  const book = need('duty') ? await new DutyStore(graph, loc, data.settings.files && data.settings.files.duty).load().catch(() => fail('duty')) : undefined;
  const events =
    hasCalendar(neis, data.settings.schoolCal) && (need('events') || useNeis)
      ? await loadCalendarEvents(neis, data.settings.schoolCal, dates[0], dates[dates.length - 1], storedCalLoader((rel) => readJson<IStoredCal>(graph, loc, rel), data.settings.schoolCal && data.settings.schoolCal.file))
          .then((r) => {
            // 학사력을 바로도 예비로도 못 읽었으면(공유 못 받은 분이 처음 열었거나 일시 오류) 학사일정 칸은 '못 읽음'으로: 이미 맞게 적은 글을 덮어쓰지 않고, 다음에 여는 분이 다시 맞춘다
            if (r.calUnread) {
              fail('events');
              res.calUnread = true;
            }
            return r.ev;
          })
          .catch(() => fail('events'))
      : undefined;
  const { siteId, listId } = await remindList(env);
  // 같은 이름 선생님: 신청한 분이 누구인지 이메일로 정한다(시간표 줄·당번 명단까지 보고, 모르면 단정하지 않음)
  const knownNames = appTeacherNames(data).concat(
    schedule && schedule.teacher ? schedule.teacher.rows.map((r) => r.name) : [],
    book ? rosterNames(book.days).concat(book.teachers.map((t) => t.name)) : []
  );
  const whoOf = (s: IDigestSub): ReturnType<typeof resolveMyName> =>
    resolveMyName({ displayName: s.name, mail: s.email }, knownNames, data.homerooms || [], homonymLinks(data.settings), book ? book.teachers : []);

  for (const date of dates) {
    // NEIS 휴업일이면 보내지 않는다
    if (events && events[date] && events[date].off) continue;
    const items = await itemsOn(env, siteId, listId, date);
    const dayFailed = failed.slice();
    const meals =
      useNeis && need('meal')
        ? await loadMeals(neis!, date).catch(() => {
            dayFailed.push('meal');
            return undefined;
          })
        : undefined;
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
    const toAdd: { title: string; email: string; html: string }[] = [];
    for (const s of subs) {
      const email = s.email.toLowerCase();
      const title = digestTitle(email, date);
      keep.push(title);
      const v: IDigestDay = {};
      const who = whoOf(s);
      if (schedule) {
        // 기본 이름만 적힌 같은 이름 줄은 두 분 모두에게 보낸다(놓치지 않게, 끝에 안내 한 줄)
        const r = myRowView(schedule.teacher, who);
        const lines = r ? slotsOn(r.row, day).map((x) => `${x.period}교시 ${x.text.replace(/\s*\n\s*/g, ' ')}`) : undefined;
        v.classes = r ? (r.shared && lines && lines.length ? lines.concat(HOMONYM_SHARED_MSG) : lines) : who.unknown ? [HOMONYM_ME_MSG] : undefined;
      }
      v.changes = changesFor(email);
      if (meals) v.meal = meals.filter((m) => m.kind !== '조식').map((m) => `${m.kind}: ${m.dishes.join(', ')}`);
      if (book) {
        const ds = myDutiesView(book.days, who, date).filter((d) => d.date === date);
        if (who.unknown && !ds.length) v.duty = [HOMONYM_ME_MSG];
        else {
          const lines = ds.map((d) => {
            const desc = slotDesc(data.settings, d.kind, d.slot);
            return `${d.kind.short} ${d.slot}${desc ? ` (${desc})` : ''}${d.shared ? ` ${HOMONYM_TAG}` : ''}`;
          });
          v.duty = ds.some((d) => d.shared) ? lines.concat(HOMONYM_SHARED_MSG) : lines;
        }
      }
      if (events && events[date]) v.events = splitEventNames(events[date].name);
      const myFailed = dayFailed.filter((p) => s.parts.indexOf(p) >= 0);
      const html = digestHtml(date, s.parts, v, env.link, myFailed);
      const cur = mine.get(title);
      if (cur) {
        // 이번에 못 읽은 칸이 있으면 이미 맞게 적어 둔 글을 덮어쓰지 않는다
        if (!cur.fields.Sent && cur.fields.Message !== html && !myFailed.length) {
          await graph.call('PATCH', `/sites/${siteId}/lists/${listId}/items/${cur.id}/fields`, { Message: html });
          res.updated++;
        }
      } else toAdd.push({ title, email: s.email, html });
    }
    if (toAdd.length) {
      // 넣기 직전에 한 번 더 본다(그사이 다른 기기가 넣었을 수 있음)
      const now = new Set((await itemsOn(env, siteId, listId, date)).map((x) => x.fields.Title));
      for (const a of toAdd) {
        if (now.has(a.title)) continue;
        await graph.addListItem(siteId, listId, { Title: a.title, NotifyDate: date, ToEmail: a.email, Message: a.html, Sent: false, Sender: '오늘 한눈에' });
        res.added++;
      }
      // 그래도 동시에 넣어 같은 글이 둘이 되었으면 하나만 남긴다
      await dedupe(env, siteId, listId, date).catch(() => 0);
    }
    // 신청 파일을 다 읽지 못했으면 '그만둔 분' 판단이 틀릴 수 있어 지우지 않는다
    if (all.failed) continue;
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
/** 잠금을 쓴 뒤 다시 읽기까지 기다리는 시간(다른 기기의 쓰기가 먼저 끝나도록) */
let lockSettleMs = 700;
/** 테스트용 */
export function setLockSettle(ms: number): void {
  lockSettleMs = ms;
}
let dailyRun: Promise<void> | undefined;

export function dailyDigestRefresh(env: IDigestEnv): Promise<void> {
  // 이 창 안에서 두 번 불려도 한 번만
  if (!dailyRun) dailyRun = dailyNow(env).finally(() => (dailyRun = undefined));
  return dailyRun;
}

/** 학사력을 못 읽은 날 다시 맞추는 횟수 */
export const DIGEST_CAL_RETRY = 3;

async function dailyNow(env: IDigestEnv): Promise<void> {
  const loc = env.data.settingsLoc;
  const today = isoDate(new Date());
  const lock = await readJson<{ day: string; at: string; by?: string; partialDay?: string; retry?: number }>(env.graph, loc, LOCK).catch(() => undefined);
  if (lock && lock.day === today) return;
  // 학사력을 못 읽은 채 끝난 날은 다음에 여는 분이 다시 맞춘다(하루 3번까지)
  const retry = lock && lock.partialDay === today ? lock.retry || 0 : 0;
  // 잠금에 내 표시를 적고 다시 읽어 내 것일 때만 돈다(여러 분이 동시에 열어도 대부분 한 명만)
  const by = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  await writeJson(env.graph, loc, LOCK, { day: today, at: new Date().toISOString(), by });
  if (lockSettleMs > 0) await new Promise((resolve) => setTimeout(resolve, lockSettleMs));
  const back = await readJson<{ day: string; by?: string }>(env.graph, loc, LOCK).catch(() => undefined);
  if (back && back.day === today && back.by && back.by !== by) return;
  try {
    const r = await refreshDigests(env);
    if (r.calUnread && retry < DIGEST_CAL_RETRY) {
      const now = await readJson<{ day: string; by?: string }>(env.graph, loc, LOCK).catch(() => undefined);
      if (!now || now.by === by) await writeJson(env.graph, loc, LOCK, { day: '', at: new Date().toISOString(), by, partialDay: today, retry: retry + 1 }).catch(() => undefined);
    }
  } catch (e) {
    // 갱신이 실패하면 그날 잠금을 푼다(다음에 여는 기기가 다시 시도). 그사이 다른 기기가 잠갔으면 건드리지 않는다
    const now = await readJson<{ day: string; by?: string }>(env.graph, loc, LOCK).catch(() => undefined);
    if (!now || now.by === by) {
      await writeJson(env.graph, loc, LOCK, { day: '', at: new Date().toISOString(), by, failedAt: new Date().toISOString() }).catch(() => undefined);
    }
    throw e;
  }
}
