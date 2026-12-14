/* eslint-disable @typescript-eslint/no-explicit-any, require-atomic-updates */
import { RoomStore, RoomConflict, IBooking, IRoom, adminCancelHtml, hiddenRooms, sendCancelNotice, HomonymNoticeError, visibleRooms, bookingNoticeHtml, mondayOf, repeatDates, isPastSlot, periodEnd, bookableError, sameEmail } from './rooms';
import { shortStamp } from './dates';
import { offDayOf } from './holidays';
import { SELF_CHAT, TestGuard } from './testGuard';
import { TextEncoder as TE, TextDecoder as TD } from 'util';
import * as fs from 'fs';
import * as path from 'path';

Object.assign(global, { TextEncoder: TE, TextDecoder: TD });

/** 메모리 속 가짜 Graph: 파일 + eTag, If-Match 검사, conflictBehavior=fail, 읽기 사이에 끼어들기 */
class FakeGraph {
  public files: { [rel: string]: { id: string; etag: number; body: string } } = {};
  public ifMatch400 = false;
  public always412 = false;
  public noEtag = false;
  public hook?: () => Promise<void>;
  private n = 0;
  private relOf(path: string): string {
    return path.replace(/^.*?特/, '特');
  }
  public async getItemByPath(_d: string, path: string): Promise<any> {
    const rel = path.replace(/^[^/]+\//, '');
    const f = this.files[rel];
    return f ? { id: f.id, name: rel, eTag: this.noEtag ? undefined : String(f.etag), rel } : undefined;
  }
  public async childAt(d: string, _f: string, rel: string): Promise<any> {
    return this.getItemByPath(d, 'x/' + rel);
  }
  public async downloadItem(it: any): Promise<ArrayBuffer> {
    const f = this.files[it.rel];
    const b = new TextEncoder().encode(f.body);
    if (this.hook) await this.hook();
    return Uint8Array.from(b).buffer as ArrayBuffer; // 테스트 영역의 ArrayBuffer(instanceof 통과)
  }
  public async upload(_d: string, path: string, data: ArrayBuffer, conflict: string): Promise<any> {
    const rel = path.replace(/^[^/]+\//, '');
    if (conflict === 'fail' && this.files[rel]) throw Object.assign(new Error('exists'), { status: 409 });
    this.files[rel] = { id: 'id' + ++this.n, etag: 1, body: new TextDecoder().decode(data) };
    return { id: this.files[rel].id };
  }
  public async uploadIn(): Promise<any> {
    throw new Error('not used');
  }
  public async call(_m: string, url: string, body: ArrayBuffer, headers?: { [k: string]: string }): Promise<any> {
    const id = url.split('/items/')[1].split('/')[0];
    const rel = Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
    if (this.always412) throw Object.assign(new Error('precondition'), { status: 412 });
    if (headers && headers['If-Match']) {
      if (this.ifMatch400) throw Object.assign(new Error('bad'), { status: 400 });
      const f = this.files[rel];
      if (headers['If-Match'] !== '*' && headers['If-Match'] !== String(f.etag)) throw Object.assign(new Error('precondition'), { status: 412 });
    }
    const f = this.files[rel];
    f.body = new TextDecoder().decode(body);
    f.etag++;
    return {};
  }
}
const mk = (g: FakeGraph): RoomStore => {
  const s = new RoomStore(g as any, { driveId: 'd', path: 'x' } as any);
  s.today = () => '2026-12-09'; // 날짜가 지나도 테스트가 그대로 돌게
  return s;
};
const B = (by: string, email: string, what = '', at = '2026-12-09T01:00:00.000Z'): IBooking => ({ by, byEmail: email, what, at });
const A = B('김하늘', 'a@s.kr', '과학');
const Bk = B('이바다', 'b@s.kr', '실험');

jest.setTimeout(30000);

describe('특별실 예약 오류 상황', () => {
  it('01 두 교사가 같은 칸을 동시에 예약 → 한 명만 성공(안 남)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 3, B('x', 'x@s.kr')); // 파일을 먼저 만들어 둔다
    await s.cancel('r1', '2026-12-10', 3);
    const res = await Promise.all([s.book('r1', '2026-12-10', 4, A).then(() => 'A'), s.book('r1', '2026-12-10', 4, Bk).then(() => 'B')].map((p) => p.catch((e) => (e instanceof RoomConflict ? 'conflict' : 'err:' + e.message))));
    expect(res.filter((x) => x === 'conflict').length).toBe(1);
    expect(res.filter((x) => x === 'A' || x === 'B').length).toBe(1);
  });

  it('02 파일이 아직 없을 때(새 주) 동시에 첫 예약 → 409 재시도로 한 명만', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    const res = await Promise.all([s.book('r1', '2026-12-14', 1, A).then(() => 'A'), s.book('r1', '2026-12-14', 1, Bk).then(() => 'B')].map((p) => p.catch((e) => (e instanceof RoomConflict ? 'conflict' : 'err:' + e.message))));
    expect(res.sort()).toEqual(expect.arrayContaining(['conflict']));
  });

  it('03 읽는 사이 다른 사람이 끼어들어도 서로 다른 칸 둘 다 남는다', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    let first = true;
    g.hook = async () => {
      if (first) {
        first = false;
        g.hook = undefined;
        await s.book('r1', '2026-12-10', 2, Bk);
      }
    };
    await s.book('r1', '2026-12-10', 3, A);
    const w = await s.week('r1', '2026-12-07');
    expect(Object.keys(w.slots).sort()).toEqual(['2026-12-10|1', '2026-12-10|2', '2026-12-10|3']);
  });

  it('04 관리자가 낡은 화면에서 남의 예약 취소 → 그사이 새로 예약한 다른 사람 예약은 지우지 않음', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, A); // 관리자가 화면에서 본 상태: 김하늘 예약
    await s.cancel('r1', '2026-12-10', 2, { byEmail: 'a@s.kr', at: A.at }); // 김하늘이 스스로 취소
    await s.book('r1', '2026-12-10', 2, Bk); // 이바다가 새로 예약
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: A.byEmail, at: A.at }); // 관리자 화면은 아직 김하늘 예약
    expect(r.removed).toBe(false);
    const w = await s.week('r1', '2026-12-07');
    expect(w.slots['2026-12-10|2'].by).toBe('이바다');
  });

  it('04b 같은 분이 다시 잡은 예약(예약 시각이 다름)도 낡은 화면에서는 지우지 않음', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, A);
    await s.book('r1', '2026-12-10', 2, B('김하늘', 'a@s.kr', '다시', '2026-12-09T03:00:00.000Z'));
    const r = await s.cancel('r1', '2026-12-10', 2, { byEmail: A.byEmail, at: A.at });
    expect(r.removed).toBe(false);
    const ok = await s.cancel('r1', '2026-12-10', 2, { byEmail: 'a@s.kr', at: '2026-12-09T03:00:00.000Z' });
    expect(ok.removed).toBe(true);
  });

  it('05 남의 예약 취소 시도(메일 불일치) → 지우지 않고 removed=false로 알림', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, A);
    const before = await s.week('r1', '2026-12-07');
    const w = await s.cancel('r1', '2026-12-10', 2, { byEmail: 'b@s.kr' });
    expect(w.slots['2026-12-10|2']).toBeDefined();
    expect(before.slots['2026-12-10|2']).toBeDefined();
    expect(w.removed).toBe(false);
    const mine = await s.cancel('r1', '2026-12-10', 2, { byEmail: 'a@s.kr', at: A.at });
    expect(mine.removed).toBe(true);
  });

  it('06 서비스가 주말·지난 날 예약을 거부(공휴일은 경고만 하고 예약됨)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await expect(s.book('r1', '2026-12-12', 1, A)).rejects.toThrow('주말'); // 토요일
    await expect(s.book('r1', '2020-01-01', 1, A)).rejects.toThrow('지난 날'); // 과거
    await expect(s.bookAll('r1', [{ date: '2026-12-10', period: 1 }, { date: '2026-12-13', period: 1 }], A)).rejects.toThrow('주말');
    await s.book('r1', '2026-12-25', 1, A); // 성탄절(금): 화면에서 경고, 예약은 됨
    await s.book('r1', '2026-12-09', 1, A); // 오늘은 됨
    expect(Object.keys(g.files).length).toBe(2);
    const w = await s.week('r1', mondayOf('2026-12-12'));
    expect(w.slots['2026-12-12|1']).toBeUndefined();
    expect(bookableError('2026-12-10', '2026-12-09')).toBeUndefined();
  });

  it('07 매주 반복은 공휴일을 그대로 포함(화면이 offDayOf로 경고)', () => {
    const dates = repeatDates('2026-12-25', 4).concat(repeatDates('2026-12-29', 16));
    const off = dates.filter((d) => offDayOf(d)).map((d) => (offDayOf(d) as { note: string }).note);
    expect(off).toEqual(expect.arrayContaining(['성탄절']));
    expect(off.length).toBeGreaterThan(0);
  });

  it('08 bookAll 되돌리기는 덮어쓴 내 기존 예약을 원래 값으로 복원', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    const old = B('김하늘', 'a@s.kr', '기존 예약 보존해야 함', '2026-12-01T00:00:00.000Z');
    await s.book('r1', '2026-12-10', 2, old); // 12월 둘째 주에 내 예약
    // 다음 주 칸에는 다른 사람 예약이 있는데 findClashes 이후에 생긴 상황을 만든다
    const nw = B('김하늘', 'a@s.kr', '새 예약', '2026-12-09T05:00:00.000Z');
    let once = true;
    const origWeek = s.week.bind(s);
    (s as any).week = async (r: string, w: string) => {
      const x = await origWeek(r, w);
      if (once) {
        once = false;
        await s.book('r1', '2026-12-17', 2, Bk); // 사전 확인 뒤에 이바다가 다음 주 칸을 잡음
      }
      return x;
    };
    const r = await s.bookAll('r1', [{ date: '2026-12-10', period: 2 }, { date: '2026-12-17', period: 2 }], nw);
    expect(r.clashes.length).toBe(1);
    const w = await s.week('r1', '2026-12-07');
    expect(w.slots['2026-12-10|2']).toBeDefined(); // 기대: 원래 내 예약은 그대로
    expect(w.slots['2026-12-10|2'].what).toBe('기존 예약 보존해야 함');
  });

  it('09 같은 사람이 같은 칸을 두 번 예약(두 번 클릭) → 에러 없이 덮어씀(안 남, 내용만 바뀜)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, B('김하늘', 'a@s.kr', '첫번째'));
    await s.book('r1', '2026-12-10', 2, B('김하늘', 'a@s.kr', '두번째'));
    const w = await s.week('r1', '2026-12-07');
    expect(w.slots['2026-12-10|2'].what).toBe('두번째');
  });

  it('10 메일·UPN이 모두 비어 있는 계정(byEmail "")끼리는 같은 사람으로 보지 않음', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, B('김하늘', '', '하늘'));
    await expect(s.book('r1', '2026-12-10', 2, B('이바다', '', '바다'))).rejects.toBeInstanceOf(RoomConflict);
  });

  it('11 대소문자만 다른 이메일은 같은 사람', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 2, B('김하늘', 'Kim@S.kr', '대문자 저장'));
    await s.book('r1', '2026-12-10', 2, B('김하늘', 'kim@s.kr', '같은 사람'));
    const w = await s.week('r1', '2026-12-07');
    expect(w.slots['2026-12-10|2'].what).toBe('같은 사람');
    expect(sameEmail('', '')).toBe(false);
  });

  it('12 If-Match를 400으로 거부하는 환경: 저장 직전 다시 읽어 비교하므로 끼어든 예약이 남는다', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    g.ifMatch400 = true;
    let first = true;
    g.hook = async () => {
      if (first) {
        first = false;
        g.hook = undefined;
        await s.book('r1', '2026-12-10', 2, Bk);
      }
    };
    await s.book('r1', '2026-12-10', 3, A); // 읽은 뒤 이바다가 끼어듦
    const w = await s.week('r1', '2026-12-07');
    expect(Object.keys(w.slots).sort()).toEqual(['2026-12-10|1', '2026-12-10|2', '2026-12-10|3']);
  });

  it('13 eTag가 없는 응답이어도 저장 직전 다시 읽어 비교하므로 끼어든 예약이 남는다', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    g.noEtag = true;
    let first = true;
    g.hook = async () => {
      if (first) {
        first = false;
        g.hook = undefined;
        await s.book('r1', '2026-12-10', 2, Bk);
      }
    };
    await s.book('r1', '2026-12-10', 3, A);
    const w = await s.week('r1', '2026-12-07');
    expect(Object.keys(w.slots).sort()).toEqual(['2026-12-10|1', '2026-12-10|2', '2026-12-10|3']);
  });

  it('14 계속 412 → 5번 뒤 안내 문구와 걸린 시간', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    g.always412 = true;
    const t = Date.now();
    await expect(s.book('r1', '2026-12-10', 2, Bk)).rejects.toThrow('다른 선생님이 같은 주를 동시에 고치고 있습니다');
    expect(Date.now() - t).toBeLessThan(5000);
  });

  it('15 주 파일이 비었으면 빈 주로 보고 다시 예약 가능, 깨졌으면 한국어 안내', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    const key = Object.keys(g.files)[0];
    g.files[key].body = '';
    expect((await s.week('r1', '2026-12-07')).slots).toEqual({});
    await s.book('r1', '2026-12-10', 2, Bk);
    expect(Object.keys((await s.week('r1', '2026-12-07')).slots)).toEqual(['2026-12-10|2']);
    g.files[key].body = '{"slots":{"2026-12-';
    await expect(s.week('r1', '2026-12-07')).rejects.toThrow('예약 파일이 손상');
  });

  it('16 주 파일 slots가 null/배열이어도 죽지 않음', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 1, A);
    const key = Object.keys(g.files)[0];
    g.files[key].body = '{"slots":null}';
    const w = await s.week('r1', '2026-12-07');
    expect(w.slots).toEqual({});
  });

  it('17 일요일·월요일 경계 mondayOf, 연말·연초·윤년', () => {
    expect(mondayOf('2026-12-13')).toBe('2026-12-07'); // 일
    expect(mondayOf('2027-01-03')).toBe('2026-12-28');
    expect(mondayOf('2028-02-29')).toBe('2028-02-28');
    expect(mondayOf('2026-10-25')).toBe('2026-10-19');
  });

  it('18 예약 시각은 이 기기 시각으로 보여 준다(UTC 문자열을 그대로 자르지 않음)', () => {
    const local = new Date(2026, 11, 9, 0, 30); // 이 기기 시각 12/9 00:30
    expect(shortStamp(new Date(local.toISOString()))).toBe('12/9 00:30');
  });

  it('19 안내 채팅: 용도·덧붙인 말의 HTML은 이스케이프, 교시 정렬', () => {
    const h = bookingNoticeHtml({
      room: '과학실<1>',
      by: '김"하늘',
      what: '<script>x</script>',
      slots: [{ date: '2026-12-10', period: 10 }, { date: '2026-12-10', period: 2 }],
      dayLabel: (d) => d,
      note: '<b>줄\n바꿈</b>',
      appName: '앱',
      link: 'https://x/?a=1&b="2"'
    });
    expect(h).not.toContain('<script>');
    expect(h).toContain('2·10교시');
    expect(h).toContain('&lt;b&gt;줄<br>바꿈');
  });

  it('20 취소: 없는 칸 취소는 저장 없이 통과(안 남)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    const w = await s.cancel('r1', '2026-12-10', 2, { byEmail: 'a@s.kr' });
    expect(w.slots).toEqual({});
    expect(w.removed).toBe(false);
    expect(Object.keys(g.files).length).toBe(0);
  });

  it('22 연속 교시 일부 겹침: bookAll은 하나도 저장하지 않음(안 남)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r1', '2026-12-10', 3, Bk);
    const r = await s.bookAll('r1', [{ date: '2026-12-10', period: 2 }, { date: '2026-12-10', period: 3 }, { date: '2026-12-10', period: 4 }], A);
    expect(r.ok).toEqual([]);
    expect(r.clashes.length).toBe(1);
    const w = await s.week('r1', '2026-12-07');
    expect(Object.keys(w.slots)).toEqual(['2026-12-10|3']);
  });

  it('23 지난 교시: 지난 날, 오늘 끝난 교시(끝 시각을 적어 둔 교시만)는 지남, 오늘 남은 교시·앞날은 아님', () => {
    const now = new Date(2026, 11, 9, 11, 0); // 12/9 11:00
    const set = { list: [], periodEnds: ['09:40', '10:40', '11:40'] };
    expect(isPastSlot('2026-12-08', 7, now, set)).toBe(true);
    expect(isPastSlot('2026-12-09', 1, now, set)).toBe(true); // 09:40 끝
    expect(isPastSlot('2026-12-09', 3, now, set)).toBe(false); // 11:40 끝
    expect(isPastSlot('2026-12-10', 1, now, set)).toBe(false);
    expect(periodEnd(1, { list: [], periodEnds: ['9:30'] })).toBe('09:30');
  });

  it('[1회차 I4·C16] 교시 끝 시각을 비워 두면 추측값으로 막지 않는다(지난 날만 지남)', () => {
    const now = new Date(2026, 11, 9, 23, 0);
    expect(periodEnd(1)).toBeUndefined();
    expect(periodEnd(12, { list: [], periodEnds: ['09:40'] })).toBeUndefined();
    expect(periodEnd(1, { list: [], periodEnds: ['25:00'] })).toBeUndefined();
    expect(isPastSlot('2026-12-09', 1, now)).toBe(false);
    expect(isPastSlot('2026-12-09', 1, now, { list: [], periodEnds: ['', '10:40'] })).toBe(false);
    expect(isPastSlot('2026-12-09', 2, now, { list: [], periodEnds: ['', '10:40'] })).toBe(true);
    expect(isPastSlot('2026-12-08', 1, now)).toBe(true);
  });

  it('[1회차 I4·C16] 저장소 book/bookAll: 교시 끝 시각이 있을 때만 오늘 지난 교시를 거부한다', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    s.now = () => new Date(2026, 11, 9, 11, 0);
    // 설정 없음: 오늘 1교시도 저장소는 받는다
    await expect(s.book('r1', '2026-12-09', 1, A)).resolves.toBeDefined();
    s.settings = { list: [], periodEnds: ['09:40', '10:40', '11:40'] };
    await expect(s.book('r1', '2026-12-09', 2, A)).rejects.toThrow('이미 끝났습니다');
    await expect(s.bookAll('r1', [{ date: '2026-12-09', period: 3 }, { date: '2026-12-09', period: 2 }], A)).rejects.toThrow('2교시는 이미 끝났습니다');
    // 끝나지 않은 교시·끝 시각이 없는 교시·다른 날은 된다
    await expect(s.book('r1', '2026-12-09', 3, A)).resolves.toBeDefined();
    await expect(s.book('r1', '2026-12-09', 6, A)).resolves.toBeDefined();
    await expect(s.bookAll('r1', [{ date: '2026-12-10', period: 1 }], A)).resolves.toMatchObject({ clashes: [] });
  });
});

describe('[2회차] 특별실 설정 화면(D 중간2)', () => {
  const dir = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
  const view = fs.readFileSync(path.join(dir, 'RoomsView.tsx'), 'utf8');
  const scss = fs.readFileSync(path.join(dir, 'ReportSorter.module.scss'), 'utf8');

  it('D2 이름 입력 칸은 고정 폭(140px)이 아니라 남는 폭을 모두 쓰고, 좁은 화면에서는 줄바꿈 배치', () => {
    expect(view).not.toMatch(/style=\{\{ width: 140 \}\} value=\{r\.name\}/);
    expect(view).toMatch(/roomNameInput/);
    expect(view).toMatch(/roomSetupTable/);
    const block = scss.slice(scss.indexOf('.roomSetupTable {'));
    expect(block).toMatch(/table-layout: fixed/);
    expect(block).toMatch(/\.roomNameInput, \.roomDescInput \{ width: 100%/);
    expect(block).toMatch(/@media \(max-width: 600px\)[\s\S]*display: grid/);
  });
});

describe('[3회차] 특별실 설정 모바일 이름 칸(D1)', () => {
  const dir = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
  const view = fs.readFileSync(path.join(dir, 'RoomsView.tsx'), 'utf8');
  const scss = fs.readFileSync(path.join(dir, 'ReportSorter.module.scss'), 'utf8');

  it('이름은 여러 줄 칸(textarea, 내용 높이에 맞춰 늘어남)이고 줄바꿈 입력은 막는다', () => {
    const comp = view.slice(view.indexOf('function RoomNameInput'));
    expect(comp).toMatch(/<textarea/);
    expect(comp).toMatch(/e\.key === 'Enter'\) e\.preventDefault\(\)/);
    expect(comp).toMatch(/replace\(\/\[\\r\\n\]\+\/g, ' '\)/);
    expect(comp).toMatch(/scrollHeight/);
    expect(view).toMatch(/<RoomNameInput value=\{r\.name\}/);
  });

  it("휴대폰: 한 줄에 '손잡이 · 이름 · 지우기', 아래 줄에 설명(전체 폭), 칸 배경·테두리 없음", () => {
    const block = scss.slice(scss.indexOf('.roomSetupTable {'));
    expect(block).toMatch(/grid-template-areas: 'handle name act' 'desc desc desc'/);
    expect(block).toMatch(/background: transparent/);
    expect(view).toMatch(/className=\{styles\.roomActCell\}/);
    expect(view).toMatch(/className=\{styles\.roomHandleCell\}/);
  });
});

describe('1.62.0 특별실 숨김 보관', () => {
  const list: IRoom[] = [{ id: 'r1', name: '과학실' }, { id: 'r2', name: '음악실', hidden: true }, { id: 'r3', name: '미술실', hidden: false }];
  it('옛 설정(hidden 없음)은 모두 보이고, 숨긴 특별실만 따로', () => {
    expect(visibleRooms([{ id: 'a', name: 'A' }]).length).toBe(1);
    expect(visibleRooms(undefined)).toEqual([]);
    expect(visibleRooms(list).map((r) => r.id)).toEqual(['r1', 'r3']);
    expect(hiddenRooms(list).map((r) => r.id)).toEqual(['r2']);
  });
  it('숨긴 특별실은 새 예약을 받지 않고, 이미 잡힌 예약은 읽고 취소할 수 있다', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    await s.book('r2', '2026-12-10', 1, A);
    s.settings = { list };
    await expect(s.book('r2', '2026-12-11', 1, A)).rejects.toThrow('숨긴 특별실');
    await expect(s.bookAll('r2', [{ date: '2026-12-11', period: 2 }], A)).rejects.toThrow('새 예약을 받지 않습니다');
    // 보이는 특별실은 그대로
    await expect(s.book('r1', '2026-12-11', 1, A)).resolves.toBeDefined();
    const w = await s.week('r2', '2026-12-07');
    expect(Object.keys(w.slots)).toEqual(['2026-12-10|1']);
    const c = await s.cancel('r2', '2026-12-10', 1, { byEmail: A.byEmail, at: A.at });
    expect(c.removed).toBe(true);
  });
  it('설정 화면: 저장된 특별실은 지우지 않고 숨기기, 숨긴 특별실 묶음에 다시 보이기', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
    expect(view).toMatch(/'특별실 숨기기'/);
    expect(view).not.toMatch(/'특별실 지우기'/);
    expect(view).toMatch(/숨긴 특별실 \{hid\.length\}곳/);
    expect(view).toMatch(/다시 보이기/);
    // 내 예약 탭은 숨긴 특별실까지(이미 잡힌 예약 보이기·취소)
    expect(view).toMatch(/<MineTab \{\.\.\.props\} store=\{store\} rooms=\{allRooms\}/);
    expect(view).toMatch(/<BookTab \{\.\.\.props\} store=\{store\} rooms=\{rooms\}/);
  });
});

describe('1.62.0 관리자가 남의 예약을 취소하면 채팅 알림', () => {
  it('문구: ○월 ○일 ○교시 ○○실 예약을 관리자 ○○○ 선생님이 취소했습니다(사유), 이스케이프', () => {
    const h = adminCancelHtml({ room: '과학실', date: '2026-12-10', period: 3, admin: '박관리', reason: '학교 <행사>', booking: A, appName: '앱' });
    expect(h).toContain('12월 10일 3교시 과학실 예약을 관리자 박관리 선생님이 취소했습니다(학교 &lt;행사&gt;).');
    expect(h).toContain('예약 내용: 과학');
    const noReason = adminCancelHtml({ room: '과학실', date: '2026-12-10', period: 3, admin: '박관리', appName: '앱' });
    expect(noReason).toContain('관리자 박관리 선생님이 취소했습니다.');
    expect(noReason).not.toContain('()');
  });
  it('예약한 선생님 메일로 계정을 찾아 1:1로 보낸다, 못 찾으면 오류(취소는 화면에서 유지)', async () => {
    const sent: string[] = [];
    const g = {
      findUser: async (email?: string) => (email === 'a@s.kr' ? { id: 'UA' } : undefined),
      sendOneOnOne: async (_me: string, other: string) => {
        sent.push(other);
        return 'normal';
      }
    };
    await sendCancelNotice(g, 'ME', A, '<b>x</b>');
    expect(sent).toEqual(['UA']);
    await expect(sendCancelNotice(g, 'ME', B('없는분', 'zz@s.kr'), 'x')).rejects.toThrow('계정을 찾지 못했습니다');
    const failing = { ...g, sendOneOnOne: async () => Promise.reject(Object.assign(new Error('Forbidden'), { status: 403 })) };
    await expect(sendCancelNotice(failing, 'ME', A, 'x')).rejects.toThrow();
  });
  it('테스트 환경(testGuard)에서는 채팅방 만들기·보내기가 나와의 채팅으로 바뀐다', async () => {
    const G = 'https://graph.microsoft.com/v1.0';
    const guard = new TestGuard(async <T,>(): Promise<T> => ({}) as T);
    const urls: string[] = [];
    const g = {
      findUser: async () => ({ id: 'UA' }),
      sendOneOnOne: async (_me: string, other: string, html: string) => {
        const made = await guard.check('POST', `${G}/chats`, { chatType: 'oneOnOne', members: [other] });
        const chatId = made.kind === 'fake' ? (made.value as { id: string }).id : 'REAL';
        const r = await guard.check('POST', `${G}/chats/${encodeURIComponent(chatId)}/messages`, { body: { contentType: 'html', content: html } });
        urls.push(r.kind === 'pass' ? r.url : 'fake');
      }
    };
    await sendCancelNotice(g, 'ME', A, adminCancelHtml({ room: '과학실', date: '2026-12-10', period: 1, admin: '박', appName: '앱' }));
    expect(urls).toEqual([`${G}/chats/${encodeURIComponent(SELF_CHAT)}/messages`]);
  });
  it('화면: 관리자가 남의 예약을 취소할 때 사유(선택) 칸이 있는 확인창, 채팅 실패해도 취소는 유지하고 안내', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
    expect(view).toMatch(/function AdminCancelDialog/);
    expect(view).toMatch(/label="사유\(선택\)"/);
    expect(view).toMatch(/예약은 취소했습니다\. 다만/);
    expect(view).toMatch(/mine \? cancel\(d, per, b\) : setAdminAsk/);
  });
});

describe('1.62 검토 1회차 특별실(Y팀: D3·I5·숨김)', () => {
  const list: IRoom[] = [{ id: 'r1', name: '과학실' }, { id: 'r2', name: '음악실' }];
  it('화면을 열어 둔 사이 숨긴 특별실: 예약 직전 설정을 다시 읽어 저장소가 거부(친절한 안내)', async () => {
    const g = new FakeGraph();
    const s = mk(g);
    s.settings = { list };
    s.freshSettings = async () => ({ list: [list[0], { ...list[1], hidden: true }] });
    await expect(s.book('r2', '2026-12-11', 1, A)).rejects.toThrow('관리자가 숨긴 특별실이라 새 예약을 받지 않습니다. 화면을 새로 고쳐');
    await expect(s.bookAll('r2', [{ date: '2026-12-11', period: 2 }], A)).rejects.toThrow('숨긴 특별실');
    expect(Object.keys((await s.week('r2', '2026-12-07')).slots)).toEqual([]);
    // 다시 읽기가 실패하면 가진 설정으로 판정(예약은 막지 않음)
    const s2 = mk(g);
    s2.settings = { list };
    s2.freshSettings = async () => Promise.reject(new Error('net'));
    await expect(s2.book('r1', '2026-12-11', 1, A)).resolves.toBeDefined();
  });
  it('I5: 예약에 메일이 없고 이름으로 찾을 때 같은 이름이 둘 이상이면 보내지 않는다', async () => {
    const sent: string[] = [];
    const base = {
      findUser: async (email?: string, name?: string) => (email === 'kim.k@s.kr' ? { id: 'UK' } : name ? { id: 'UN' } : undefined),
      sendOneOnOne: async (_me: string, other: string) => {
        sent.push(other);
      }
    };
    const noMail = (by: string): IBooking => ({ by, byEmail: '', what: '', at: '2026-12-01T00:00:00Z' });
    // 앱이 아는 같은 이름 묶음인데 기본 이름만
    await expect(sendCancelNotice(base, 'ME', noMail('김영수'), 'x', { homonyms: ['김영수'] })).rejects.toThrow('같은 이름 선생님이 있어 알림을 보내지 못했습니다');
    await expect(sendCancelNotice(base, 'ME', noMail('김영수'), 'x', { homonyms: ['김영수'] })).rejects.toBeInstanceOf(HomonymNoticeError);
    // 괄호 이름이 연결표에 있으면 그 계정으로
    await sendCancelNotice(base, 'ME', noMail('김영수(국어)'), 'x', { homonyms: ['김영수'], links: [{ name: '김영수(국어)', email: 'kim.k@s.kr' }] });
    expect(sent).toEqual(['UK']);
    // 괄호 이름이어도 계정을 모르면 보내지 않음
    await expect(sendCancelNotice(base, 'ME', noMail('김영수(수학)'), 'x', { homonyms: ['김영수'] })).rejects.toBeInstanceOf(HomonymNoticeError);
    // 학교 계정에 같은 표시 이름의 교직원 계정이 둘 이상(학생 계정은 세지 않음)
    const dir = (n: string[]): typeof base & { call: <T>(m: string, u: string) => Promise<T> } => ({
      ...base,
      call: async <T,>(): Promise<T> => ({ value: n.map((upn, i) => ({ id: `U${i}`, userPrincipalName: upn })) }) as unknown as T
    });
    await expect(sendCancelNotice(dir(['a@s.kr', 'b@s.kr']), 'ME', noMail('박철수'), 'x', { homonyms: [] })).rejects.toBeInstanceOf(HomonymNoticeError);
    sent.length = 0;
    await sendCancelNotice(dir(['a@s.kr', '26_10101@s.kr']), 'ME', noMail('박철수'), 'x', { homonyms: [] });
    expect(sent).toEqual(['UN']);
    // 메일이 있으면 예전대로 메일로
    sent.length = 0;
    await sendCancelNotice(base, 'ME', { ...noMail('김영수'), byEmail: 'kim.k@s.kr' }, 'x', { homonyms: ['김영수'] });
    expect(sent).toEqual(['UK']);
  });
  it('화면: 같은 이름이면 취소는 유지하고 보내지 못했다고 안내, 앱의 같은 이름 목록을 넘긴다', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
    expect(view).toMatch(/sendCancelNotice\(p\.graph, p\.data\.me\.id, b, html, \{ homonyms: appHomonyms\(p\.data\), \.\.\.homonymKnown\(p\.data\) \}\)/);
    expect(view).toMatch(/e instanceof HomonymNoticeError/);
    expect(view).toMatch(/store\.freshSettings = async/);
  });
  it('D3: 내 예약 표는 480px 이하에서 카드형, 숨긴 특별실 꼬리표 줄바꿈, 다시 보이기 단추 크게, 확인창 예약 수', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
    const css = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/ReportSorter.module.scss'), 'utf8');
    expect(view).not.toMatch(/minWidth: 480/);
    expect(view).toMatch(/styles\.roomMineTable/);
    const block = css.slice(css.indexOf('.roomMineTable {'), css.indexOf('.roomHiddenList'));
    expect(block).toMatch(/@media \(max-width: 480px\)/);
    expect(block).toMatch(/min-width: 0/);
    expect(block).toMatch(/thead \{ display: none; \}/);
    expect(block).toMatch(/\.roomHiddenTag \{ display: inline-block; margin-left: 6px; white-space: normal; \}/);
    expect(css).toMatch(/\.roomUnhideBtn \{[^}]*min-height: 32px/);
    expect(view).toMatch(/className=\{styles\.roomUnhideBtn\}/);
    // M-41·M-27: 주 수 제한 없이 있는 주 파일만 읽는다
    expect(view).toMatch(/앞으로 잡힌 예약 \$\{n\}건/);
    expect(view).toMatch(/store\.weeksIn\(/);
  });
  it('숨긴 특별실 묶음: 관리자가 남은 예약을 볼 수 있게 예약 N건 보기', () => {
    const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
    expect(view).toMatch(/function HiddenRoomRow/);
    expect(view).toMatch(/`예약 \$\{list\.length\}건 보기`/);
    expect(view).toMatch(/<HiddenRoomRow/);
  });
});

describe('[1.62 2회차] 숨긴 특별실과 같은 이름(C13)', () => {
  const view = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/RoomsView.tsx'), 'utf8');
  it('이름이 겹치면 어느 이름인지와 숨긴 특별실 포함임을 알린다', () => {
    expect(view).not.toContain("text: '같은 이름의 특별실이 있습니다.'");
    expect(view).toContain('(숨긴 특별실 포함). 아래 숨긴 특별실을 다시 보이게 하거나 다른 이름을 적어 주세요.');
    expect(view).toMatch(/hiddenList\.some\(\(r\) => r\.name === dup\)/);
  });
});
