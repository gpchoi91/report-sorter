import { IAppConfig } from './config';
import { findRemindList } from './remindList';
import { Graph, getAllPages } from './graph';
import { IScheduleGrid, IScheduleRow, ISlot } from './schedule';
import { findSameName, homonymBases } from './names';
import { isoDate } from './dates';
import { offDayOf } from './holidays';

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

/** 당일 알림 글에서 바뀐 수업 줄('· …')만. 그런 줄이 없으면 머리말·꼬리말을 뺀 나머지 */
export function noticeLines(text: string): string[] {
  const lines = text
    .split('\n')
    .map((l) => l.trim())
    .filter(Boolean);
  const dots = lines.filter((l) => l.charAt(0) === '·').map((l) => l.replace(/^·\s*/, ''));
  return dots.length ? dots : lines.filter((l) => l.charAt(0) !== '※' && l.indexOf('⏰') !== 0);
}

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
    .filter((x) => me.indexOf((x.fields.ToEmail || '').toLowerCase()) >= 0 && (x.fields.Title || '').indexOf('당번') !== 0 && (x.fields.Title || '').indexOf('한눈에|') !== 0 && (x.fields.Title || '').indexOf('감독') !== 0)
    .forEach((x) => noticeLines(htmlToText(x.fields.Message || '')).forEach((l) => out.indexOf(l) < 0 && out.push(l)));
  return out;
}
