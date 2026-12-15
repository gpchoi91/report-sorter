import { Graph, IDriveItem, friendlyError, isStatus, isStudentAccount } from './graph';
import { homonymEmail } from './names';
import { IStoreLocation } from './store';
import { addDays } from './duty';
import { isoDate } from './dates';
import { pool } from './circular';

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
  /**
   * 숨김(보관, 1.62.0): 설정에서 '숨기기'한 특별실. 예약 화면 목록에서 빠지고 새 예약을 받지 않는다.
   * 이미 잡힌 예약은 내 예약 탭에 그대로 보이고 취소할 수 있다. 옛 설정에는 없음(= 보임)
   */
  hidden?: boolean;
}

/** 예약 화면에 보이는 특별실(숨긴 것 빼고) */
export const visibleRooms = (list: IRoom[] | undefined): IRoom[] => (list || []).filter((r) => !r.hidden);
/** 숨긴(보관한) 특별실 */
export const hiddenRooms = (list: IRoom[] | undefined): IRoom[] => (list || []).filter((r) => !!r.hidden);

export interface IRoomSettings {
  list: IRoom[];
  /** 하루 교시 수(기본 7) */
  periods?: number;
  /**
   * 교시마다 끝나는 시각('HH:mm', 1교시부터). 관리 › 특별실에서 적는다.
   * 적힌 교시만 오늘 이미 끝났으면 예약을 막고, 비어 있으면 지난 교시 막기를 하지 않는다(학교마다 시정이 달라 추측하지 않음)
   */
  periodEnds?: string[];
}

export interface IBooking {
  by: string;
  byEmail: string;
  /** 예약한 분의 계정 id(M-28: 계정 메일이 바뀌어도 자기 예약을 알아보게). 옛 예약·API 예약에는 없음 */
  byId?: string;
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

/** 같은 분인가(대소문자 무시, 빈 메일은 누구와도 같지 않음) */
export const sameEmail = (a?: string, b?: string): boolean => !!a && !!b && a.trim().toLowerCase() === b.trim().toLowerCase();

/** 예약한 분이 이 사람인가: 메일이 같거나, 둘 다 계정 id가 있고 같으면(M-28: 메일이 바뀐 선생님도 자기 예약을 알아봄) */
export const isBooker = (b: Pick<IBooking, 'byEmail' | 'byId'> | undefined, who: { email?: string; id?: string }): boolean =>
  !!b && (sameEmail(b.byEmail, who.email) || (!!b.byId && !!who.id && b.byId === who.id));

/** 같은 예약(같은 분이 같은 때 잡은 것)인가: 다시 시도할 때 내 예약이 이미 들어갔는지 볼 때(R2C-8) */
const isSame = (cur: IBooking | undefined, b: IBooking): boolean => !!cur && cur.at === b.at && isBooker(cur, { email: b.byEmail, id: b.byId });

/** '무엇' 글자 수 한도 */
export const MAX_WHAT = 100;
/** 오늘부터 이 날 수 안의 날만 예약할 수 있다(M-27: 잊힌 먼 예약을 막는다, 반복 예약 포함) */
export const MAX_AHEAD_DAYS = 183;

/** 'H:mm'·'HH:mm' 글을 'HH:mm'으로(시각이 아니면 undefined) */
export function normTime(v: string | undefined): string | undefined {
  const m = /^(\d{1,2}):(\d{2})$/.exec((v || '').trim());
  if (!m || Number(m[1]) > 23 || Number(m[2]) > 59) return undefined;
  return `${m[1].padStart(2, '0')}:${m[2]}`;
}

/** n교시가 끝나는 시각('HH:mm'). 설정에 없거나 시각 모양이 아니면 undefined(그 교시는 지난 교시 막기를 하지 않음) */
export function periodEnd(period: number, s?: IRoomSettings): string | undefined {
  return normTime(s && s.periodEnds ? s.periodEnds[period - 1] : undefined);
}

/** 교시 끝 시각이 하나라도 적혀 있나 */
export function hasPeriodEnds(s?: IRoomSettings): boolean {
  return !!s && !!s.periodEnds && s.periodEnds.some((x) => !!normTime(x));
}

/** 그 칸이 이미 지났는가(지난 날, 또는 오늘 이미 끝난 교시: 교시 끝 시각을 적어 둔 교시만) */
export function isPastSlot(date: string, period: number, now: Date, s?: IRoomSettings): boolean {
  const today = isoDate(now);
  if (date !== today) return date < today;
  const end = periodEnd(period, s);
  if (!end) return false;
  const hm = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
  return hm >= end;
}

/** 예약할 수 없는 날이면 그 까닭(주말·지난 날·너무 먼 날) */
export function bookableError(date: string, today: string): string | undefined {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return `날짜 모양이 이상합니다(${date}).`;
  const [y, m, d] = date.split('-').map(Number);
  const dt = new Date(y, m - 1, d);
  if (dt.getFullYear() !== y || dt.getMonth() !== m - 1 || dt.getDate() !== d) return `없는 날짜입니다(${date}).`;
  const dow = dt.getDay();
  if (dow === 0 || dow === 6) return `${date}은(는) 주말이라 예약할 수 없습니다.`;
  if (date < today) return `${date}은(는) 이미 지난 날이라 예약할 수 없습니다.`;
  const last = addDays(today, MAX_AHEAD_DAYS);
  if (date > last) return `${date}은(는) 너무 먼 날이라 예약할 수 없습니다. 오늘부터 약 6달(${last}까지) 안의 날만 예약할 수 있습니다.`;
  return undefined;
}

export class RoomStore {
  /** 오늘(테스트에서 바꿔 끼울 수 있게) */
  public today: () => string = () => isoDate();
  /** 지금 시각(테스트에서 바꿔 끼울 수 있게). 같은 날 지난 교시 판정용 */
  public now: () => Date = () => new Date();
  /** 특별실 설정(교시 끝 시각). 있을 때만 오늘 이미 끝난 교시를 거부한다 */
  public settings: IRoomSettings | undefined;
  /**
   * 예약 직전에 지금 저장된 특별실 설정을 다시 읽는 함수(1.62 검토 1회차). 화면을 열어 둔 사이 관리자가 특별실을 숨겼어도
   * 저장소가 새 예약을 거부한다. 못 읽으면(undefined) 가진 설정으로 판정
   */
  public freshSettings: (() => Promise<IRoomSettings | undefined>) | undefined;

  constructor(private graph: Graph, private loc: IStoreLocation) {}

  private rel(roomId: string, week: string): string {
    return `${ROOMS_DIR}/${roomId}/${week}.json`;
  }

  private async item(rel: string): Promise<IDriveItem | undefined> {
    if (this.loc.folderId) return this.graph.childAt(this.loc.driveId, this.loc.folderId, rel);
    return this.graph.getItemByPath(this.loc.driveId, `${this.loc.path}/${rel}`);
  }

  /** 파일 내용(글자)과 주 예약. 빈 파일은 빈 주, 깨진 파일은 한국어 안내 */
  private async readRaw(it: IDriveItem, roomId: string, week: string): Promise<{ text: string; w: IRoomWeek }> {
    const buf = await this.graph.downloadItem(it, this.loc.driveId);
    let text: string;
    let w: IRoomWeek | undefined;
    if (buf instanceof ArrayBuffer) {
      text = new TextDecoder('utf-8').decode(buf);
      if (text.trim()) {
        try {
          w = JSON.parse(text) as IRoomWeek;
        } catch {
          throw new Error(
            `예약 파일이 손상되어 읽지 못했습니다(${this.rel(roomId, week)}). 관리자에게 알려 주세요. 앱 설정 폴더에서 이 파일을 지우면 그 주 예약이 비워지고 다시 쓸 수 있습니다.`
          );
        }
      }
    } else {
      w = buf as IRoomWeek;
      text = JSON.stringify(buf);
    }
    const slots = w && w.slots && typeof w.slots === 'object' && !Array.isArray(w.slots) ? w.slots : {};
    return { text, w: { room: roomId, week, slots } };
  }

  /** 한 특별실의 한 주 */
  public async week(roomId: string, week: string): Promise<IRoomWeek> {
    const it = await this.item(this.rel(roomId, week));
    if (!it) return { room: roomId, week, slots: {} };
    return (await this.readRaw(it, roomId, week)).w;
  }

  /**
   * 한 특별실에서 from~to 주(월요일 날짜, 둘 다 포함)에 있는 예약 파일만 읽는다(M-41: 없는 주까지 하나씩 묻지 않게).
   * 폴더 목록 1번 + 있는 주 파일만 읽고, 읽지 못한 주는 failed에 모은다(M-16: 한 주 실패로 전체가 오류가 되지 않게)
   */
  public async weeksIn(roomId: string, from: string, to: string): Promise<{ weeks: IRoomWeek[]; failed: string[] }> {
    const dir = await this.item(`${ROOMS_DIR}/${roomId}`);
    if (!dir) return { weeks: [], failed: [] };
    const kids = await this.graph.listChildren(this.loc.driveId, dir.id);
    const want = kids
      .map((k) => ({ k, week: (/^(\d{4}-\d{2}-\d{2})\.json$/.exec(k.name) || [])[1] }))
      .filter((x): x is { k: IDriveItem; week: string } => !!x.week && x.week >= from && x.week <= to)
      .sort((a, b) => (a.week < b.week ? -1 : 1));
    const weeks: IRoomWeek[] = [];
    const failed: string[] = [];
    await pool(want, 6, async (x) => {
      try {
        weeks.push((await this.readRaw(x.k, roomId, x.week)).w);
      } catch {
        failed.push(x.week);
      }
    });
    weeks.sort((a, b) => (a.week < b.week ? -1 : 1));
    return { weeks, failed: failed.sort() };
  }

  /**
   * 주 파일을 읽어 change로 고친 뒤 저장. 그사이 다른 분이 고쳤으면 다시 읽어 되풀이한다.
   * change가 false를 돌려주면 저장하지 않는다. changed: 저장했는가(또는 앞선 시도의 저장이 이미 들어가 원하는 상태가 됐는가)
   *
   * reached: 다시 시도할 때 '내가 원한 상태가 이미 됐는가'(R2C-8). 앞선 시도에서 저장 요청을 보냈는데
   * 확인 읽기가 어긋나거나(다른 분이 그 뒤에 씀) 응답만 잃어 다시 돌았으면, 두 번째 change는 할 일이 없어 false를 준다.
   * 이때 reached가 참이면 실패(changed=false)가 아니라 저장된 것으로 돌려준다(취소했는데 '이미 취소됨'으로 보이지 않게).
   */
  private async modify(
    roomId: string,
    week: string,
    change: (w: IRoomWeek) => boolean,
    reached?: (w: IRoomWeek) => boolean
  ): Promise<{ w: IRoomWeek; changed: boolean }> {
    const rel = this.rel(roomId, week);
    /** 앞선 시도에서 저장 요청을 보냈는가(성공 여부는 모름) */
    let sent = false;
    for (let attempt = 0; attempt < 5; attempt++) {
      // 같은 주소로 연달아 읽으면 캐시된 판이 올 수 있어 매번 새로 묻는다
      const it = await this.item(rel);
      const read = it ? await this.readRaw(it, roomId, week) : { text: '', w: { room: roomId, week, slots: {} } as IRoomWeek };
      const w = read.w;
      if (!change(w)) return { w, changed: sent && !!reached && reached(w) };
      try {
        sent = true;
        if (!it) {
          if (this.loc.folderId) await this.graph.uploadIn(this.loc.driveId, this.loc.folderId, rel, enc(w), 'fail');
          else await this.graph.upload(this.loc.driveId, `${this.loc.path}/${rel}`, enc(w), 'fail');
        } else {
          const url = `/drives/${this.loc.driveId}/items/${it.id}/content`;
          let guarded = !!it.eTag;
          if (guarded) {
            try {
              await this.graph.call('PUT', url, enc(w), { 'If-Match': it.eTag as string });
            } catch (e) {
              // If-Match를 받지 않는 환경(400)이면 아래의 '다시 읽어 비교' 방식으로
              if (!isStatus(e, 400)) throw e;
              guarded = false;
            }
          }
          if (!guarded) {
            // eTag로 지킬 수 없으면: 저장 직전에 다시 읽어 그사이 바뀌었으면 처음부터 다시
            const again = await this.item(rel);
            const now = again ? (await this.readRaw(again, roomId, week)).text : '';
            if (!again || again.id !== it.id || now !== read.text) throw Object.assign(new Error('changed'), { status: 412 });
            const mine = JSON.stringify(w.slots);
            await this.graph.call('PUT', url, enc(w));
            // 다시 읽은 때와 쓴 때 사이에 다른 분이 썼을 수 있다(M-25): 쓴 뒤 다시 읽어 내 내용이 그대로인지 확인하고,
            // 다르면(다른 분 저장이 내 것을 덮었거나 내가 덮었으면) 처음부터 다시 한다
            const after = await this.item(rel);
            const got = after ? (await this.readRaw(after, roomId, week)).w : undefined;
            if (!got || JSON.stringify(got.slots) !== mine) throw Object.assign(new Error('changed'), { status: 412 });
          }
        }
        return { w, changed: true };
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

  /** 숨긴 특별실이면 새 예약 거부(취소는 됨). 예약 직전 설정을 다시 읽어 판정한다 */
  private async checkRoom(roomId: string): Promise<void> {
    if (this.freshSettings) {
      const latest = await this.freshSettings().catch(() => undefined);
      if (latest) this.settings = latest;
    }
    const list = (this.settings && this.settings.list) || [];
    const r = list.find((x) => x.id === roomId);
    // 등록된 특별실이 있는데 그 목록에 없는 번호면 거부(M-8: 아무 번호로 예약 폴더가 생기지 않게)
    if (!r && list.length) throw new Error('그런 특별실이 없습니다. 앱을 닫았다 다시 연 뒤 특별실을 다시 골라 주세요.');
    if (r && r.hidden)
      throw new Error(`'${r.name}'은(는) 관리자가 숨긴 특별실이라 새 예약을 받지 않습니다. 앱을 닫았다 다시 연 뒤 다른 특별실을 골라 주세요. 이미 잡힌 예약은 내 예약 탭에서 취소할 수 있습니다.`);
  }

  private checkDates(dates: string[]): void {
    const today = this.today();
    for (const d of dates) {
      const bad = bookableError(d, today);
      if (bad) throw new Error(bad);
    }
  }

  /** 교시 번호(1..하루 교시 수)와 '무엇' 길이 확인(M-8) */
  private checkInput(slots: { date: string; period: number }[], b: IBooking): void {
    const max = periodsOf(this.settings);
    for (const x of slots)
      if (!Number.isInteger(x.period) || x.period < 1 || x.period > max) throw new Error(`교시는 1~${max}교시 가운데서 골라 주세요(${x.period}).`);
    if ((b.what || '').length > MAX_WHAT) throw new Error(`'쓰는 일'은 ${MAX_WHAT}자까지 적어 주세요.`);
  }

  /** 오늘 이미 끝난 교시(교시 끝 시각을 적어 둔 교시만)면 거부 */
  private checkPeriods(slots: { date: string; period: number }[]): void {
    if (!hasPeriodEnds(this.settings)) return;
    const now = this.now();
    const today = this.today();
    for (const x of slots)
      if (x.date === today && isPastSlot(x.date, x.period, now, this.settings))
        throw new Error(`오늘 ${x.period}교시는 이미 끝났습니다(${periodEnd(x.period, this.settings)} 끝). 다른 칸을 골라 주세요.`);
  }

  /** 예약. 이미 다른 분이 잡은 칸이면 RoomConflict. 주말·지난 날은 거부 */
  public async book(roomId: string, date: string, period: number, b: IBooking): Promise<IRoomWeek> {
    await this.checkRoom(roomId);
    this.checkInput([{ date, period }], b);
    this.checkDates([date]);
    this.checkPeriods([{ date, period }]);
    const key = slotKey(date, period);
    let clash: IBooking | undefined;
    const { w } = await this.modify(roomId, mondayOf(date), (x) => {
      const cur = x.slots[key];
      if (cur && !isBooker(cur, { email: b.byEmail, id: b.byId })) {
        clash = cur;
        return false;
      }
      x.slots[key] = b;
      return true;
    }, (x) => isSame(x.slots[key], b));
    if (clash) throw new RoomConflict(clash);
    return w;
  }

  /** 이 칸들 가운데 다른 분이 이미 잡은 칸(예약 전에 먼저 확인) */
  public async findClashes(roomId: string, slots: { date: string; period: number }[], byEmail: string, byId?: string): Promise<{ key: string; booking: IBooking }[]> {
    const weeks: string[] = [];
    slots.forEach((x) => weeks.indexOf(mondayOf(x.date)) < 0 && weeks.push(mondayOf(x.date)));
    const got = await Promise.all(weeks.map((w) => this.week(roomId, w)));
    const out: { key: string; booking: IBooking }[] = [];
    for (const x of slots) {
      const w = got[weeks.indexOf(mondayOf(x.date))];
      const key = slotKey(x.date, x.period);
      const cur = w.slots[key];
      if (cur && !isBooker(cur, { email: byEmail, id: byId })) out.push({ key, booking: cur });
    }
    return out;
  }

  /**
   * 모두 잡거나 하나도 잡지 않는다. 겹치는 칸이 하나라도 있으면 아무것도 저장하지 않고 clashes로 알려 준다
   * (주를 나눠 저장하다 그사이 다른 분이 잡았으면 앞서 잡은 칸을 원래대로 되돌린다).
   */
  public async bookAll(roomId: string, slots: { date: string; period: number }[], b: IBooking): Promise<{ ok: string[]; clashes: { key: string; booking: IBooking }[] }> {
    await this.checkRoom(roomId);
    this.checkInput(slots, b);
    this.checkDates(slots.map((x) => x.date));
    this.checkPeriods(slots);
    const first = await this.findClashes(roomId, slots, b.byEmail, b.byId);
    if (first.length) return { ok: [], clashes: first };
    const byWeek: { [week: string]: string[] } = {};
    for (const x of slots) (byWeek[mondayOf(x.date)] = byWeek[mondayOf(x.date)] || []).push(slotKey(x.date, x.period));
    /** 저장한 주와, 덮어쓰기 전 값(없던 칸은 undefined) */
    const done: { week: string; prev: { [key: string]: IBooking | undefined } }[] = [];
    /** 앞서 잡은 주를 되돌린다(이번에 넣은 칸이 그대로일 때만: 없던 칸은 지우고, 덮어쓴 내 예약은 원래 값으로). 되돌리지 못한 칸 */
    const undo = async (): Promise<string[]> => {
      const left: string[] = [];
      for (const d of done)
        await this.modify(roomId, d.week, (x) => {
          let any = false;
          for (const key of Object.keys(d.prev)) {
            const cur = x.slots[key];
            if (!cur || cur.at !== b.at || !isBooker(cur, { email: b.byEmail, id: b.byId })) continue;
            const old = d.prev[key];
            if (old) x.slots[key] = old;
            else delete x.slots[key];
            any = true;
          }
          return any;
        }).catch(() => {
          left.push(...Object.keys(d.prev));
        });
      return left;
    };
    for (const week of Object.keys(byWeek).sort()) {
      let bad: { key: string; booking: IBooking }[] = [];
      const prev: { [key: string]: IBooking | undefined } = {};
      try {
        await this.modify(roomId, week, (x) => {
          bad = [];
          for (const key of byWeek[week]) {
            const cur = x.slots[key];
            if (cur && !isBooker(cur, { email: b.byEmail, id: b.byId })) bad.push({ key, booking: cur });
          }
          if (bad.length) return false;
          for (const key of byWeek[week]) {
            // 다시 시도할 때 앞선 저장이 이미 들어가 있으면(내 이번 예약) 처음 본 값을 그대로 둔다(되돌릴 때 이번 예약으로 '되돌리지' 않게)
            if (!(key in prev) || !isSame(x.slots[key], b)) prev[key] = x.slots[key];
            x.slots[key] = b;
          }
          return true;
        });
      } catch (e) {
        // 네트워크 오류·되풀이 충돌 등 어떤 오류든 앞서 잡은 주를 되돌린다(M-7: '실패'로 보이는데 앞 주 예약이 남지 않게)
        const left = await undo();
        if (!left.length) throw e;
        const shown = left.map((k) => {
          const x = splitSlot(k);
          return `${x.date} ${x.period}교시`;
        });
        throw new Error(
          `예약하다 멈췄습니다(${friendlyError(e)}). 앞서 잡은 칸 일부를 되돌리지 못해 남아 있습니다: ${shown.join(', ')}. 내 예약 탭에서 확인해 필요 없으면 취소해 주세요.`
        );
      }
      if (bad.length) {
        await undo();
        return { ok: [], clashes: bad };
      }
      done.push({ week, prev });
    }
    return { ok: slots.map((x) => slotKey(x.date, x.period)), clashes: [] };
  }

  /**
   * 예약 취소. expect를 주면 지금 그 칸이 화면에서 본 그 예약(같은 분·같은 예약 시각)일 때만 지운다.
   * removed: 실제로 지웠는가(false면 이미 취소됐거나 그사이 다른 분 예약으로 바뀜)
   */
  public async cancel(
    roomId: string,
    date: string,
    period: number,
    expect?: { byEmail?: string; at?: string; byId?: string },
    opts?: { allowPast?: boolean }
  ): Promise<IRoomWeek & { removed: boolean }> {
    // 지난 날 예약은 사용 기록이라 지우지 않는다(M-9: API로도 막힘). 관리 작업에서만 allowPast
    if (!(opts && opts.allowPast) && /^\d{4}-\d{2}-\d{2}$/.test(date) && date < this.today())
      throw new Error(`${date}은(는) 이미 지난 날이라 예약을 취소할 수 없습니다(사용 기록으로 남깁니다).`);
    const key = slotKey(date, period);
    const r = await this.modify(roomId, mondayOf(date), (x) => {
      const cur = x.slots[key];
      if (!cur) return false;
      if (
        expect &&
        expect.byEmail !== undefined &&
        !(isBooker(cur, { email: expect.byEmail, id: expect.byId }) || (!expect.byEmail && !cur.byEmail))
      )
        return false;
      if (expect && expect.at !== undefined && cur.at !== expect.at) return false;
      delete x.slots[key];
      return true;
    }, (x) => !x.slots[key]);
    return { ...r.w, removed: r.changed };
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

/** 관리자가 남의 예약을 취소했을 때 예약한 선생님께 보내는 채팅(1.62.0) */
export function adminCancelHtml(o: {
  room: string;
  date: string;
  period: number;
  admin: string;
  reason?: string;
  booking?: IBooking;
  appName: string;
  link?: string;
}): string {
  const [, m, d] = o.date.split('-').map(Number);
  const reason = (o.reason || '').trim().replace(/\s+/g, ' ');
  const what = o.booking && o.booking.what ? ` (예약 내용: ${escHtml(o.booking.what)})` : '';
  return [
    `<b>📍 ${escHtml(o.room)} 예약 취소 안내</b><br>`,
    `${m}월 ${d}일 ${o.period}교시 ${escHtml(o.room)} 예약을 관리자 ${escHtml(o.admin)} 선생님이 취소했습니다${reason ? `(${escHtml(reason)})` : ''}.${what}<br>`,
    o.link ? `<br>👉 <a href="${escHtml(o.link)}">${escHtml(o.appName)} › 특별실 예약 보기</a><br>` : '',
    `<br><i style="color:#888">※ ${escHtml(o.appName)} 앱으로 보낸 메시지입니다.</i>`
  ].join('');
}

/** 같은 이름 선생님이 있어 1:1 알림을 보내지 않음(1.62 I5) */
export const HOMONYM_NOTICE_MSG = '같은 이름 선생님이 있어 알림을 보내지 못했습니다';

export class HomonymNoticeError extends Error {
  constructor() {
    super(`${HOMONYM_NOTICE_MSG}.`);
    Object.setPrototypeOf(this, HomonymNoticeError.prototype);
  }
}

/**
 * 예약한 선생님께 1:1 채팅 보내기(계정은 예약에 적힌 메일로 찾음). 못 찾거나 못 보내면 오류.
 * 메일이 없어 이름으로 찾을 때 같은 이름 선생님이 둘 이상이면(앱이 아는 같은 이름 묶음, 또는 학교 계정에 같은 표시 이름이 둘 이상)
 * 누구인지 모르므로 보내지 않고 HomonymNoticeError(1.62 I5). 괄호 이름은 담임 명단·연결표 이메일로 찾는다.
 * 채팅은 graph를 거치므로 테스트 환경에서는 나와의 채팅으로 바뀐다(testGuard).
 */
export async function sendCancelNotice(
  graph: {
    findUser: (email?: string, name?: string) => Promise<{ id: string } | undefined>;
    sendOneOnOne: (myId: string, otherId: string, html: string) => Promise<unknown>;
    /** 이름으로 찾을 때 같은 표시 이름 계정 수를 세는 데 쓴다(없으면 findUser만) */
    call?: <T>(method: string, url: string) => Promise<T>;
  },
  myId: string,
  b: IBooking,
  html: string,
  known?: { homonyms: string[]; homerooms?: { teacherName: string; teacherEmail?: string }[]; links?: { name: string; email: string }[] }
): Promise<void> {
  let u: { id: string } | undefined;
  if (b.byEmail) u = await graph.findUser(b.byEmail, undefined);
  else {
    const look = homonymEmail(b.by, (known && known.homonyms) || [], (known && known.homerooms) || [], (known && known.links) || []);
    if (look.kind === 'unknown') throw new HomonymNoticeError();
    if (look.kind === 'email') u = await graph.findUser(look.email, undefined);
    else {
      if (graph.call) {
        const r = await graph.call<{ value: { id: string; userPrincipalName?: string }[] }>(
          'GET',
          `/users?$select=id,userPrincipalName&$filter=displayName eq '${b.by.replace(/'/g, "''")}'`
        );
        const staff = ((r && r.value) || []).filter((x) => !isStudentAccount(x.userPrincipalName));
        if (staff.length >= 2) throw new HomonymNoticeError();
      }
      u = await graph.findUser(undefined, b.by);
    }
  }
  if (!u) throw new Error(`${b.by} 선생님 계정을 찾지 못했습니다.`);
  await graph.sendOneOnOne(myId, u.id, html);
}

/**
 * 교시 끝 시각이 앞 교시보다 늦지 않은 교시 번호(0부터). 빈 칸·잘못 적은 칸은 건너뛰고 적힌 앞 교시와 비교한다(M-26).
 * ends는 'HH:mm'으로 맞춘 값(맞추지 못한 칸은 '' 또는 undefined)
 */
export function endsOutOfOrder(ends: (string | undefined)[]): number[] {
  const out: number[] = [];
  let last = '';
  ends.forEach((e, i) => {
    if (!e) return;
    if (last && e <= last) out.push(i);
    else last = e;
  });
  return out;
}
