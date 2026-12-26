import { IAppConfig } from './config';
import { findRemindList } from './remindList';
import { Graph, getAllPages } from './graph';
import { IScheduleGrid, IScheduleRow, ISlot } from './schedule';
import { IMyName, findSameName, homonymBases, mineOf, myNames } from './names';
import { DUTY_KINDS, IDutyDay, IMyDuty, splitKey } from './duty';
import { isoDate } from './dates';
import { offDayOf } from './holidays';
import { CANCEL_MARK, CANCEL_NOTE, isCancelledLine, uncancelled } from './classChange';

/**
 * 처음 화면 '오늘 한눈에': 오늘(주말·공휴일이면 다음 평일) 내 수업, 수업 변경 알림, 당번.
 */

export interface ITarget {
  date: string;
  /** 월=0 … 금=4 */
  day: number;
  /** 오늘이 아니라 다음 수업일(주말·공휴일 다음)을 미리 보여 주는지 */
  ahead: boolean;
  /** 오늘이 평일 공휴일이면 그 이름(예: 성탄절) */
  off?: string;
}

const DAY_NAMES = ['월요일', '화요일', '수요일', '목요일', '금요일'];
/** '월요일 미리 보기'처럼 쓰는 요일 이름 */
export const dayName = (t: ITarget): string => DAY_NAMES[t.day] || '';

/** 오늘(주말·공휴일이면 다음 평일, 공휴일 건너뜀) */
export function targetDay(now: Date = new Date()): ITarget {
  const d = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const w0 = d.getDay();
  const todayOff = w0 !== 0 && w0 !== 6 ? offDayOf(isoDate(d)) : undefined;
  if (w0 !== 0 && w0 !== 6 && !todayOff) return { date: isoDate(d), day: w0 - 1, ahead: false };
  for (let i = 0; i < 30; i++) {
    d.setDate(d.getDate() + 1);
    const w = d.getDay();
    if (w === 0 || w === 6 || offDayOf(isoDate(d))) continue;
    return { date: isoDate(d), day: w - 1, ahead: true, ...(todayOff ? { off: todayOff.note } : {}) };
  }
  return { date: isoDate(d), day: Math.max(0, d.getDay() - 1), ahead: true };
}

/**
 * 교사 시간표에서 내 줄(이름이 같거나 '김철수(국어)'처럼 붙은 것).
 * 같은 이름 선생님(괄호만 다름)이 있으면 괄호까지 같아야 내 줄(homonyms: 그 화면의 같은 이름 목록, 없으면 시간표 줄로 셈)
 */
export function myRow(grid: IScheduleGrid | undefined, myName: string, homonyms?: string[]): IScheduleRow | undefined {
  if (!grid) return undefined;
  const names = grid.rows.map((r) => r.name);
  const n = findSameName(names, myName, homonyms || homonymBases(names));
  return n === undefined ? undefined : grid.rows.find((r) => r.name === n);
}

/**
 * 보기용 내 줄(오늘 한눈에·시간표): 괄호까지 같은 줄이 있으면 그 줄('mine'), 없고 같은 이름인데 기본 이름만 적힌 줄이 있으면
 * 두 분 모두에게 보이게 그 줄('shared'). 내가 누구인지 몰라도 기본 이름만 적힌 줄은 보인다.
 */
export function myRowView(grid: IScheduleGrid | undefined, who: IMyName, homonyms: string[] = who.homonyms): { row: IScheduleRow; shared: boolean } | undefined {
  if (!grid) return undefined;
  if (!who.unknown) {
    for (const n of myNames(who)) {
      const r = myRow(grid, n, homonyms);
      if (r) return { row: r, shared: false };
    }
  }
  const sh = grid.rows.find((r) => mineOf(r.name, who, homonyms) === 'shared');
  return sh ? { row: sh, shared: true } : undefined;
}

/**
 * 보기용 내 당번(오늘 한눈에·내 당번·아침 알림): 같은 이름 선생님이 있는데 칸에 기본 이름만 적혔으면
 * 놓치지 않게 두 분 모두에게 보이고 shared로 표시한다(과도기 안전). 내가 누구인지 몰라도 그런 칸은 보인다.
 */
export function myDutiesView(days: IDutyDay[], who: IMyName, from?: string, homonyms: string[] = who.homonyms): IMyDuty[] {
  const out: IMyDuty[] = [];
  for (const d of days) {
    if (from && d.date < from) continue;
    const mine: IMyDuty[] = [];
    for (const key of Object.keys(d.cells)) {
      const m = mineOf(d.cells[key], who, homonyms);
      if (!m) continue;
      const { kind, slot } = splitKey(key);
      if (kind) mine.push(m === 'shared' ? { date: d.date, kind, slot, shared: true } : { date: d.date, kind, slot });
    }
    mine.sort((a, b) => DUTY_KINDS.indexOf(a.kind) - DUTY_KINDS.indexOf(b.kind));
    out.push(...mine);
  }
  return out;
}

/** 학사일정에서 그날이 휴업일(재량휴업일·방학)이면 그 일정 이름. 아니면 undefined */
export function offEventName(events: { date: string; name: string; off: boolean }[], date: string): string | undefined {
  const e = events.find((x) => x.date === date && x.off);
  return e ? e.name || '휴업일' : undefined;
}

export function slotsOn(row: IScheduleRow | undefined, day: number): ISlot[] {
  if (!row) return [];
  return row.slots.filter((s) => s.day === day && s.text).sort((a, b) => a.period - b.period);
}

/** 채팅용 HTML → 줄바꿈을 살린 글 */
export function htmlToText(html: string): string {
  return html
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|h\d)>/gi, '\n')
    .replace(/<li[^>]*>/gi, '• ')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, '&')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** (취소) 표시(R22C-2). 수업 변경 쪽(classChange)에 두고 여기서도 쓴다 */
export { CANCEL_MARK, CANCEL_NOTE, isCancelledLine, uncancelled };

/** 당일 알림 글에서 바뀐 수업 줄('· …')만. 그런 줄이 없으면 머리말·꼬리말을 뺀 나머지 */
export function noticeLines(text: string): string[] {
  const lines = text
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
  const dots = lines.filter((l) => l.charAt(0) === '·').map((l) => l.replace(/^·\s*/, ''));
  return dots.length ? dots : lines.filter((l) => l.charAt(0) !== '※' && l.indexOf('⏰') !== 0);
}

/** 알림 목록 제목이 수업 변경 알림인지(당번·감독·연수증 독촉·오늘 한눈에 글이 아님). 화면과 아침 채팅이 함께 쓴다 */
export const isChangeTitle = (title: string | undefined): boolean => !/^(당번|감독|연수\||한눈에\|)/.test(title || '');

/** 그날 나에게 가는 수업 변경 알림 줄(당번 알림은 뺌, 같은 줄은 한 번). 목록이 없으면 [] */
export async function myChangeNotices(graph: Graph, cfg: IAppConfig, date: string, emails: string[]): Promise<string[]> {
  const siteId = await graph.getSiteId(cfg.siteUrl);
  const list = await findRemindList(graph, siteId, cfg);
  if (!list) return [];
  const r = await getAllPages<{ fields: { Title?: string; ToEmail?: string; Message?: string } }>(
    graph,
    `/sites/${siteId}/lists/${list.id}/items?$expand=fields($select=Title,ToEmail,Message)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
    { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
  );
  const me = emails.filter(Boolean).map((e) => e.toLowerCase());
  const out: string[] = [];
  r.value
    .filter((x) => me.indexOf((x.fields.ToEmail || '').toLowerCase()) >= 0 && isChangeTitle(x.fields.Title))
    .forEach((x) => noticeLines(htmlToText(x.fields.Message || '')).forEach((l) => out.indexOf(l) < 0 && out.push(l)));
  return out;
}
