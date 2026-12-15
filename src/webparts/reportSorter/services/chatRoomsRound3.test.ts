/* eslint-disable @typescript-eslint/no-explicit-any */
// 3회차 고침(채팅·투표·회람·특별실) 서비스 시험. 이름·주소는 모두 지어낸 것
import { RoomStore, IBooking } from './rooms';
import { TextEncoder as TE, TextDecoder as TD } from 'util';

Object.assign(global, { TextEncoder: TE, TextDecoder: TD });

/**
 * 메모리 속 가짜 Graph(경로 = id). 저장 요청 하나하나에 끼어들 수 있다:
 * onPut(id, n)이 'lost'면 저장은 들어가지만 응답만 412로 잃고, 'fail'이면 저장하지 않고 네트워크 오류.
 * ifMatch400이면 If-Match 머리글을 받지 않는 환경(400)처럼 군다. afterPut은 저장 직후 다른 분이 끼어드는 자리
 */
class FlakyGraph {
  public files: { [p: string]: { body: string; etag: number } } = {};
  public puts = 0;
  public ifMatch400 = false;
  public onPut?: (id: string, n: number) => 'lost' | 'fail' | undefined;
  public afterPut?: (id: string) => void;
  public async getItemByPath(_d: string, p: string): Promise<any> {
    if (this.files[p]) return { id: p, name: p.split('/').pop(), eTag: String(this.files[p].etag) };
    return Object.keys(this.files).some((k) => k.indexOf(`${p}/`) === 0) ? { id: p, name: p.split('/').pop(), folder: {} } : undefined;
  }
  public async downloadItem(it: any): Promise<ArrayBuffer> {
    return Uint8Array.from(new TextEncoder().encode(this.files[it.id].body)).buffer as ArrayBuffer;
  }
  public async upload(_d: string, p: string, data: ArrayBuffer, conflict: string): Promise<any> {
    if (conflict === 'fail' && this.files[p]) throw Object.assign(new Error('exists'), { status: 409 });
    this.files[p] = { body: new TextDecoder().decode(data), etag: 1 };
    return { id: p, eTag: '1' };
  }
  public async call(method: string, url: string, body?: ArrayBuffer, headers?: { [k: string]: string }): Promise<any> {
    const m = /^\/drives\/[^/]+\/items\/(.+?)\/content$/.exec(url);
    if (method !== 'PUT' || !m) return {};
    const id = m[1];
    const f = this.files[id];
    if (headers && headers['If-Match']) {
      if (this.ifMatch400) throw Object.assign(new Error('bad request'), { status: 400 });
      if (headers['If-Match'] !== String(f.etag)) throw Object.assign(new Error('precondition'), { status: 412 });
    }
    const what = this.onPut ? this.onPut(id, ++this.puts) : undefined;
    if (what === 'fail') throw Object.assign(new Error('network'), { status: 503 });
    f.body = new TextDecoder().decode(body as ArrayBuffer);
    f.etag++;
    if (this.afterPut) this.afterPut(id);
    // 저장은 들어갔는데 응답을 잃음(다시 보낸 요청이 바뀐 판에 걸린 경우와 같음)
    if (what === 'lost') throw Object.assign(new Error('precondition'), { status: 412 });
    return { id, eTag: String(f.etag) };
  }
  /** 다른 선생님이 같은 주 파일에 칸 하나를 더 씀 */
  public otherWrites(id: string, key: string, b: IBooking): void {
    const f = this.files[id];
    const w = JSON.parse(f.body);
    w.slots[key] = b;
    f.body = JSON.stringify(w);
    f.etag++;
  }
}

const LOC = { driveId: 'd', path: 'cfg' } as any;
const rel = (room: string, week: string): string => `cfg/특별실 예약/${room}/${week}.json`;
const bk = (by: string, email: string, at = '2026-12-09T01:00:00.000Z'): IBooking => ({ by, byEmail: email, what: '수업', at });
const storeOf = (g: FlakyGraph): RoomStore => {
  const s = new RoomStore(g as any, LOC);
  s.today = () => '2026-12-09';
  return s;
};

describe('특별실 3회차: 다시 시도할 때 이미 된 일은 성공으로(R2C-8)', () => {
  it('취소 저장은 들어갔는데 응답을 잃어도 취소됨(removed)으로 돌려준다', async () => {
    const g = new FlakyGraph();
    const s = storeOf(g);
    const mine = bk('가선생', 'ga@s.kr');
    await s.book('r1', '2026-12-10', 2, mine);
    g.onPut = (_id, n) => (n === 1 ? 'lost' : undefined);
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: mine.byEmail, at: mine.at });
    expect(r.removed).toBe(true);
    expect(r.slots['2026-12-10|2']).toBeUndefined();
  });

  it('If-Match를 못 쓰는 환경: 취소 뒤 다른 분이 곧바로 써서 확인 읽기가 어긋나도 취소됨으로 본다', async () => {
    const g = new FlakyGraph();
    g.ifMatch400 = true;
    const s = storeOf(g);
    const mine = bk('가선생', 'ga@s.kr');
    await s.book('r1', '2026-12-10', 2, mine);
    let once = true;
    g.afterPut = (id) => {
      if (!once) return;
      once = false;
      g.otherWrites(id, '2026-12-11|3', bk('나선생', 'na@s.kr'));
    };
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: mine.byEmail, at: mine.at });
    expect(r.removed).toBe(true);
    // 다른 분 예약은 그대로
    expect(r.slots['2026-12-11|3'].by).toBe('나선생');
  });

  it('그사이 다른 분 예약으로 바뀐 칸은 여전히 취소하지 않는다(removed=false)', async () => {
    const g = new FlakyGraph();
    const s = storeOf(g);
    const mine = bk('가선생', 'ga@s.kr');
    await s.book('r1', '2026-12-10', 2, mine);
    // 화면이 본 예약과 다른 예약(다른 때)이 칸에 있음
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: mine.byEmail, at: '2026-12-01T00:00:00.000Z' });
    expect(r.removed).toBe(false);
    expect(r.slots['2026-12-10|2'].by).toBe('가선생');
  });

  it('예약 저장 응답을 잃어 다시 돌아도 겹침 오류가 아니라 예약됨', async () => {
    const g = new FlakyGraph();
    const s = storeOf(g);
    await s.book('r1', '2026-12-10', 1, bk('가선생', 'ga@s.kr'));
    g.onPut = (_id, n) => (n === 1 ? 'lost' : undefined);
    const w = await s.book('r1', '2026-12-10', 2, bk('가선생', 'ga@s.kr', '2026-12-09T02:00:00.000Z'));
    expect(w.slots['2026-12-10|2'].at).toBe('2026-12-09T02:00:00.000Z');
  });

  it('반복 예약: 응답을 잃고 다시 돈 주가 있어도, 뒤 주가 실패하면 그 주를 이번 예약으로 되돌리지 않고 비운다', async () => {
    const g = new FlakyGraph();
    const s = storeOf(g);
    // 세 주 파일을 미리 만들어 둔다(모두 PUT 경로로 저장되게)
    for (const d of ['2026-12-11', '2026-12-18', '2026-12-23']) await s.book('r1', d, 7, bk('다선생', 'da@s.kr'));
    const week2 = rel('r1', '2026-12-14');
    const week3 = rel('r1', '2026-12-21');
    let lostOnce = true;
    g.onPut = (id) => {
      if (id === week2 && lostOnce) {
        lostOnce = false;
        return 'lost';
      }
      return id === week3 ? 'fail' : undefined;
    };
    const slots = ['2026-12-10', '2026-12-17', '2026-12-24'].map((date) => ({ date, period: 2 }));
    await expect(s.bookAll('r1', slots, bk('가선생', 'ga@s.kr', '2026-12-09T03:00:00.000Z'))).rejects.toThrow();
    g.onPut = undefined;
    for (const w of ['2026-12-07', '2026-12-14', '2026-12-21']) {
      const slotsNow = (await s.week('r1', w)).slots;
      expect(Object.keys(slotsNow).filter((k) => /\|2$/.test(k))).toEqual([]);
      // 다른 분 예약은 남는다
      expect(Object.keys(slotsNow).filter((k) => /\|7$/.test(k)).length).toBe(1);
    }
  });
});
