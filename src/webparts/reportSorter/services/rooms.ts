import { Graph, IDriveItem, isStatus } from './graph';
import { IStoreLocation } from './store';
import { addDays } from './duty';

/**
 * 특별실 예약.
 * 앱 설정 폴더 '특별실 예약/{특별실 번호}/{그 주 월요일}.json' 한 파일에 한 주 예약을 담는다.
 * 고칠 때는 읽은 판(eTag)과 같을 때만 저장(If-Match)해서, 두 분이 같은 칸을 동시에 잡아도 한 분만 들어간다.
 */

export const ROOMS_DIR = '특별실 예약';

export interface IRoom {
  /** 바뀌지 않는 번호(폴더 이름) */
  id: string;
  name: string;
  desc?: string;
}

export interface IRoomSettings {
  list: IRoom[];
  /** 하루 교시 수(기본 7) */
  periods?: number;
}

export interface IBooking {
  by: string;
  byEmail: string;
  /** 무엇(예: 2-3 과학 실험) */
  what: string;
  at: string;
}

export interface IRoomWeek {
  room: string;
  week: string;
  /** '2026-12-07|3' → 예약 */
  slots: { [key: string]: IBooking };
}

export const slotKey = (date: string, period: number): string => `${date}|${period}`;

export function splitSlot(key: string): { date: string; period: number } {
  const [date, p] = key.split('|');
  return { date, period: Number(p) };
}

/** 그 날이 든 주의 월요일 */
export function mondayOf(iso: string): string {
  const [y, m, d] = iso.split('-').map(Number);
  const dow = new Date(y, m - 1, d).getDay();
  return addDays(iso, dow === 0 ? -6 : 1 - dow);
}

export function newRoomId(): string {
  return `r${Date.now().toString(36)}${Math.floor(Math.random() * 1296).toString(36)}`;
}

export const periodsOf = (s?: IRoomSettings): number => Math.max(1, Math.min(10, (s && s.periods) || 7));

export class RoomConflict extends Error {
  constructor(public booking: IBooking) {
    super(`이미 ${booking.by} 선생님이 예약했습니다${booking.what ? `(${booking.what})` : ''}.`);
    Object.setPrototypeOf(this, RoomConflict.prototype);
  }
}

const enc = (o: unknown): ArrayBuffer => {
  const b = new TextEncoder().encode(JSON.stringify(o, undefined, 1));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
};

export class RoomStore {
  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private rel(roomId: string, week: string): string {
    return `${ROOMS_DIR}/${roomId}/${week}.json`;
  }

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  private async readItem(it: IDriveItem, roomId: string, week: string): Promise<IRoomWeek> {
    const buf = await this.graph.downloadItem(it, this.loc.driveId);
    const w = (buf instanceof ArrayBuffer ? JSON.parse(new TextDecoder('utf-8').decode(buf)) : buf) as IRoomWeek;
    return { room: roomId, week, slots: (w && w.slots) || {} };
  }

  /** 한 특별실의 한 주 */
  public async week(roomId: string, week: string): Promise<IRoomWeek> {
    const it = await this.item(this.rel(roomId, week));
    if (!it) return { room: roomId, week, slots: {} };
    return this.readItem(it, roomId, week);
  }

  /**
   * 주 파일을 읽어 change로 고친 뒤 저장. 그사이 다른 분이 고쳤으면 다시 읽어 되풀이한다.
   * change가 false를 돌려주면 저장하지 않는다.
   */
  private async modify(roomId: string, week: string, change: (w: IRoomWeek) => boolean): Promise<IRoomWeek> {
    const rel = this.rel(roomId, week);
    for (let attempt = 0; attempt < 5; attempt++) {
      // 같은 주소로 연달아 읽으면 캐시된 판이 올 수 있어 매번 새로 묻는다
      const it = await this.item(rel);
      const w = it ? await this.readItem(it, roomId, week) : { room: roomId, week, slots: {} };
      if (!change(w)) return w;
      try {
        if (!it) {
          if (this.loc.folderId) await this.graph.uploadIn(this.loc.driveId, this.loc.folderId, rel, enc(w), 'fail');
          else await this.graph.upload(this.loc.driveId, `${this.loc.path}/${rel}`, enc(w), 'fail');
        } else {
          const url = `/drives/${this.loc.driveId}/items/${it.id}/content`;
          try {
            await this.graph.call('PUT', url, enc(w), { 'If-Match': it.eTag || '*' });
          } catch (e) {
            // If-Match를 받지 않는 환경이면(400) 그냥 저장
            if (!isStatus(e, 400)) throw e;
            await this.graph.call('PUT', url, enc(w));
          }
        }
        return w;
      } catch (e) {
        // 409: 그사이 다른 분이 파일을 만듦, 412: 그사이 다른 분이 고침 → 다시
        if (isStatus(e, 409) || isStatus(e, 412)) {
          await new Promise((resolve) => setTimeout(resolve, 200 + Math.random() * 400));
          continue;
        }
        throw e;
      }
    }
    throw new Error('다른 선생님이 같은 주를 동시에 고치고 있습니다. 잠시 뒤 다시 해 주세요.');
  }

  /** 예약. 이미 다른 분이 잡은 칸이면 RoomConflict */
  public async book(roomId: string, date: string, period: number, b: IBooking): Promise<IRoomWeek> {
    const key = slotKey(date, period);
    let clash: IBooking | undefined;
    const w = await this.modify(roomId, mondayOf(date), (x) => {
      const cur = x.slots[key];
      if (cur && cur.byEmail !== b.byEmail) {
        clash = cur;
        return false;
      }
      x.slots[key] = b;
      return true;
    });
    if (clash) throw new RoomConflict(clash);
    return w;
  }

  /**
   * 여러 칸 한꺼번에 예약(주마다 한 번 저장). 다른 분이 잡은 칸은 건너뛰고 clashes로 알려 준다.
   */
  public async bookMany(
    roomId: string,
    slots: { date: string; period: number }[],
    b: IBooking
  ): Promise<{ ok: string[]; clashes: { key: string; booking: IBooking }[] }> {
    const byWeek: { [week: string]: string[] } = {};
    for (const x of slots) {
      const w = mondayOf(x.date);
      (byWeek[w] = byWeek[w] || []).push(slotKey(x.date, x.period));
    }
    const ok: string[] = [];
    const clashes: { key: string; booking: IBooking }[] = [];
    for (const week of Object.keys(byWeek).sort()) {
      let got: string[] = [];
      let bad: { key: string; booking: IBooking }[] = [];
      await this.modify(roomId, week, (x) => {
        got = [];
        bad = [];
        for (const key of byWeek[week]) {
          const cur = x.slots[key];
          if (cur && cur.byEmail !== b.byEmail) bad.push({ key, booking: cur });
          else {
            x.slots[key] = b;
            got.push(key);
          }
        }
        return got.length > 0;
      });
      ok.push(...got);
      clashes.push(...bad);
    }
    return { ok, clashes };
  }

  /** 이 칸들 가운데 다른 분이 이미 잡은 칸(예약 전에 먼저 확인) */
  public async findClashes(roomId: string, slots: { date: string; period: number }[], byEmail: string): Promise<{ key: string; booking: IBooking }[]> {
    const weeks: string[] = [];
    slots.forEach((x) => weeks.indexOf(mondayOf(x.date)) < 0 && weeks.push(mondayOf(x.date)));
    const got = await Promise.all(weeks.map((w) => this.week(roomId, w)));
    const out: { key: string; booking: IBooking }[] = [];
    for (const x of slots) {
      const w = got[weeks.indexOf(mondayOf(x.date))];
      const key = slotKey(x.date, x.period);
      const cur = w.slots[key];
      if (cur && cur.byEmail !== byEmail) out.push({ key, booking: cur });
    }
    return out;
  }

  /**
   * 모두 잡거나 하나도 잡지 않는다. 겹치는 칸이 하나라도 있으면 아무것도 저장하지 않고 clashes로 알려 준다
   * (주를 나눠 저장하다 그사이 다른 분이 잡았으면 앞서 잡은 칸을 되돌린다).
   */
  public async bookAll(roomId: string, slots: { date: string; period: number }[], b: IBooking): Promise<{ ok: string[]; clashes: { key: string; booking: IBooking }[] }> {
    const first = await this.findClashes(roomId, slots, b.byEmail);
    if (first.length) return { ok: [], clashes: first };
    const byWeek: { [week: string]: string[] } = {};
    for (const x of slots) (byWeek[mondayOf(x.date)] = byWeek[mondayOf(x.date)] || []).push(slotKey(x.date, x.period));
    const done: { week: string; keys: string[] }[] = [];
    for (const week of Object.keys(byWeek).sort()) {
      let bad: { key: string; booking: IBooking }[] = [];
      await this.modify(roomId, week, (x) => {
        bad = [];
        for (const key of byWeek[week]) {
          const cur = x.slots[key];
          if (cur && cur.byEmail !== b.byEmail) bad.push({ key, booking: cur });
        }
        if (bad.length) return false;
        for (const key of byWeek[week]) x.slots[key] = b;
        return true;
      });
      if (bad.length) {
        // 앞서 잡은 주를 되돌린다(이번에 넣은 것만)
        for (const d of done)
          await this.modify(roomId, d.week, (x) => {
            let any = false;
            for (const key of d.keys)
              if (x.slots[key] && x.slots[key].at === b.at && x.slots[key].byEmail === b.byEmail) {
                delete x.slots[key];
                any = true;
              }
            return any;
          }).catch(() => undefined);
        return { ok: [], clashes: bad };
      }
      done.push({ week, keys: byWeek[week] });
    }
    return { ok: slots.map((x) => slotKey(x.date, x.period)), clashes: [] };
  }

  /** 예약 취소. who가 있으면 그분 예약일 때만 */
  public async cancel(roomId: string, date: string, period: number, who?: string): Promise<IRoomWeek> {
    const key = slotKey(date, period);
    return this.modify(roomId, mondayOf(date), (x) => {
      const cur = x.slots[key];
      if (!cur || (who && cur.byEmail !== who)) return false;
      delete x.slots[key];
      return true;
    });
  }
}

/** 매주 반복 예약할 날들(같은 요일, n주) */
export function repeatDates(date: string, weeks: number): string[] {
  const out: string[] = [];
  for (let i = 0; i < Math.max(1, weeks); i++) out.push(addDays(date, i * 7));
  return out;
}

const escHtml = (s: string): string => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c] as string);

/** 특별실 예약 안내 채팅(예약한 선생님이 고른 선생님께) */
export function bookingNoticeHtml(o: {
  room: string;
  by: string;
  what: string;
  slots: { date: string; period: number }[];
  dayLabel: (d: string) => string;
  note?: string;
  appName: string;
  link?: string;
}): string {
  const byDate: { [d: string]: number[] } = {};
  o.slots.forEach((s) => (byDate[s.date] = (byDate[s.date] || []).concat(s.period)));
  const lines = Object.keys(byDate)
    .sort()
    .map((d) => `· ${escHtml(o.dayLabel(d))} ${byDate[d].sort((a, b) => a - b).join('·')}교시<br>`);
  const note = (o.note || '').trim();
  return [
    `<b>📍 ${escHtml(o.room)} 예약 안내</b><br>`,
    `${escHtml(o.by)} 선생님이 ${escHtml(o.room)}을(를) 예약했습니다.${o.what.trim() ? ` (${escHtml(o.what.trim())})` : ''}<br>`,
    ...lines,
    note ? `<br>💬 ${escHtml(note).replace(/\r?\n/g, '<br>')}<br>` : '',
    o.link ? `<br>👉 <a href="${escHtml(o.link)}">${escHtml(o.appName)} › 특별실 예약 보기</a><br>` : '',
    `<br><i style="color:#888">※ ${escHtml(o.appName)} 앱으로 보낸 메시지입니다.</i>`
  ].join('');
}
