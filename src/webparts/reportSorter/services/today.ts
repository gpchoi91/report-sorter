import { DEFAULT_CONFIG, IAppConfig } from './config';
import { Graph } from './graph';
import { REMIND_LIST } from './classChange';
import { IScheduleGrid, IScheduleRow, ISlot } from './schedule';
import { sameTeacher } from './timetable';
import { isoDate } from './dates';

/**
 * 처음 화면 '오늘 한눈에': 오늘(주말이면 다음 월요일) 내 수업, 수업 변경 알림, 당번.
 */

export interface ITarget {
  date: string;
  /** 월=0 … 금=4 */
  day: number;
  /** 주말이라 다음 월요일을 보여 주는지 */
  ahead: boolean;
}

export function targetDay(now: Date = new Date()): ITarget {
  const d = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const w = d.getDay();
  if (w === 0 || w === 6) {
    d.setDate(d.getDate() + (w === 6 ? 2 : 1));
    return { date: isoDate(d), day: 0, ahead: true };
  }
  return { date: isoDate(d), day: w - 1, ahead: false };
}

/** 교사 시간표에서 내 줄(이름이 같거나 '김철수(국어)'처럼 붙은 것) */
export function myRow(grid: IScheduleGrid | undefined, myName: string): IScheduleRow | undefined {
  if (!grid) return undefined;
  return grid.rows.find((r) => r.name === myName) || grid.rows.find((r) => sameTeacher(r.name, myName));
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
  const list = await graph.getList(siteId, cfg.remindListName || DEFAULT_CONFIG.remindListName || REMIND_LIST);
  if (!list) return [];
  const r = await graph.call<{ value: { fields: { Title?: string; ToEmail?: string; Message?: string } }[] }>(
    'GET',
    `/sites/${siteId}/lists/${list.id}/items?$expand=fields($select=Title,ToEmail,Message)&$filter=fields/NotifyDate eq '${date}'&$top=999`,
    undefined,
    { Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly' }
  );
  const me = emails.filter(Boolean).map((e) => e.toLowerCase());
  const out: string[] = [];
  r.value
    .filter((x) => me.indexOf((x.fields.ToEmail || '').toLowerCase()) >= 0 && (x.fields.Title || '').indexOf('당번') !== 0 && (x.fields.Title || '').indexOf('한눈에|') !== 0 && (x.fields.Title || '').indexOf('감독') !== 0)
    .forEach((x) => noticeLines(htmlToText(x.fields.Message || '')).forEach((l) => out.indexOf(l) < 0 && out.push(l)));
  return out;
}
