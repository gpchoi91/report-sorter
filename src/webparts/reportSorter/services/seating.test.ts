/** 자리 배치 규칙·저장·종이 자리표 시험. 이름은 지어낸 값, 가짜 드라이브만 쓴다 */
import * as fs from 'fs';
import * as path from 'path';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from './graph';
import { setAppEnv } from './env';
import { featureTabs } from './guides';
import { PAPER, fitImage, jpegPdf, sheetLayout } from './seatSheet';
import { SEAT_PLANS_MAX, isSeatChanged, loadSeatPlans, removeSeatPlan, saveSeatPlan, seatFileName } from './seatStore';
import { SAVED_DIR, isNoOneDrive } from './savedMsgs';
import {
  ISeatPlan,
  ISeatStudent,
  SEATING_LIVE,
  copyPlan,
  dateText,
  fillSeats,
  isSeat,
  matchRoster,
  newPlan,
  pinStudent,
  planText,
  readPlan,
  resizePlan,
  rosterDiff,
  seatCells,
  seatLabel,
  seatOfStudent,
  seatsShort,
  seatingOpen,
  shownCols,
  shownRows,
  shuffled,
  swapSeats,
  toggleCell,
  toggleCol,
  toggleRow,
  unpinStudent
} from './seating';

const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;

const S = (n: number): ISeatStudent[] => Array.from({ length: n }, (_, i) => ({ id: `104${String(i + 1).padStart(2, '0')}`, name: `가상${String.fromCharCode(0xac00 + ((n - i) % 27) * 588)}${i + 1}` }));
const P = (n: number = 27): ISeatPlan => newPlan({ year: 2026, grade: 1, cls: 4, date: '2027-03-02', count: n });
const RAND = { order: 'random' as const, dir: 'row' as const, from: 'left' as const };
const ids = (p: ISeatPlan): string[] => Object.keys(p.seats).map((k) => p.seats[k].id).sort();

afterEach(() => setAppEnv('production'));

describe('운영에도 열림', () => {
  it('운영과 테스트 모두 학생 탭 바로 옆에 보인다', () => {
    expect(SEATING_LIVE).toBe(true);
    expect(seatingOpen()).toBe(true);
    expect(featureTabs('myclass').map((t) => t.key).slice(0, 4)).toEqual(['timetable', 'students', 'seats', 'reports']);
    setAppEnv('test');
    expect(featureTabs('myclass').map((t) => t.key).slice(0, 4)).toEqual(['timetable', 'students', 'seats', 'reports']);
    const old = { tabs: { myclass: { order: ['students', 'timetable', 'reports', 'volunteer', 'teachers', 'notify', 'asks', 'password', 'chat'] } } };
    expect(featureTabs('myclass', old as never).map((t) => t.key).slice(0, 2)).toEqual(['students', 'seats']);
  });
  it('편의 기능 API(서버)는 이 기능을 모른다', () => {
    const dir = path.resolve(process.cwd(), 'api/src');
    fs.readdirSync(dir).forEach((f) => expect([f, /seatStore|seating|자리 배치/.test(fs.readFileSync(path.join(dir, f), 'utf8'))]).toEqual([f, false]));
  });
});

describe('교실 모양', () => {
  it('처음에는 두 명씩 세 줄, 반 인원이 다 앉을 만큼', () => {
    [1, 6, 7, 27, 30, 35].forEach((n) => expect(seatsShort(P(n), n)).toBe(0));
    expect([P(27).rows, P(27).cols, seatCells(P(27)).length]).toEqual([5, 8, 30]);
  });
  it('통로·비운 자리는 앉지 않고, 다시 누르면 되돌아온다', () => {
    let p = toggleCell(P(), '4-3');
    expect(isSeat(p, 4, 3)).toBe(false);
    expect(seatCells(p)).toHaveLength(29);
    p = toggleRow(p, 0);
    expect(seatCells(p)).toHaveLength(23);
    expect(seatCells(toggleRow(p, 0))).toHaveLength(29);
    expect(seatCells(toggleCol(P(), 2))).toHaveLength(35);
  });
  it('줄·칸을 줄이면 그 자리 학생과 미리 정함도 함께 빠진다', () => {
    const p = pinStudent(P(), '4-7', S(1)[0]);
    const q = resizePlan(p, 4, 8);
    expect([ids(q), q.pins]).toEqual([[], []]);
    expect(resizePlan(p, 99, 0)).toMatchObject({ rows: 20, cols: 1 });
  });
  it('다음 자리표는 지난번 교실 모양 그대로, 학생은 비움', () => {
    const p = fillSeats(toggleCell(P(), '4-3'), S(27), RAND)!;
    const n = newPlan({ year: 2026, grade: 1, cls: 4, date: '2027-04-01', count: 27 }, p);
    expect([n.rows, n.cols, n.offCols, n.off, n.seats, n.pins]).toEqual([5, 8, [2, 5], ['4-3'], {}, []]);
    expect(n.key).not.toBe(p.key);
  });
  it('채우는 차례: 가로·세로, 왼쪽·오른쪽', () => {
    const p = P();
    expect(seatCells(p, 'row', 'left').slice(0, 3)).toEqual(['0-0', '0-1', '0-3']);
    expect(seatCells(p, 'row', 'right').slice(0, 3)).toEqual(['0-7', '0-6', '0-4']);
    expect(seatCells(p, 'col', 'left').slice(0, 2)).toEqual(['0-0', '1-0']);
    expect(seatCells(p, 'col', 'right')[0]).toBe('0-7');
  });
});

describe('채우기·바꾸기', () => {
  it('모두 한 번씩 앉고, 미리 정한 학생은 몇 번을 섞어도 그대로', () => {
    const st = S(27);
    let p = pinStudent(pinStudent(P(), '0-3', st[4]), '0-4', st[20]);
    for (let i = 0; i < 40; i++) {
      p = fillSeats(p, st, RAND)!;
      expect(ids(p)).toEqual(st.map((s) => s.id));
      expect([p.seats['0-3'].id, p.seats['0-4'].id]).toEqual([st[4].id, st[20].id]);
    }
  });
  it('학번순·이름순', () => {
    const st = [{ id: '10403', name: '가' }, { id: '10401', name: '다' }, { id: '10402', name: '나' }];
    const row = (o: 'id' | 'name'): string[] => { const p = fillSeats(P(3), st, { order: o, dir: 'row', from: 'left' })!; return ['0-0', '0-1', '0-3'].map((k) => p.seats[k].name); };
    expect(row('id')).toEqual(['다', '나', '가']);
    expect(row('name')).toEqual(['가', '나', '다']);
  });
  it('자리가 모자라면 바꾸지 않는다', () => expect(fillSeats(P(6), S(7), RAND)).toBeUndefined());
  it('섞기는 치우치지 않는다(세 명을 6,000번: 여섯 차례가 고르게)', () => {
    let x = 7;
    const rnd = (): number => (x = (x * 48271) % 2147483647) / 2147483647;
    const n: { [k: string]: number } = {};
    for (let i = 0; i < 6000; i++) { const k = shuffled(['a', 'b', 'c'], rnd).join(''); n[k] = (n[k] || 0) + 1; }
    expect(Object.keys(n)).toHaveLength(6);
    Object.keys(n).forEach((k) => expect(Math.abs(n[k] - 1000)).toBeLessThan(150));
  });
  it('명단에서 빠진 학생은 미리 정했어도 다시 섞을 때 앉히지 않는다', () => {
    const st = S(5);
    const p = fillSeats(pinStudent(P(5), '0-0', st[0]), st.slice(1), RAND)!;
    expect([seatOfStudent(p, st[0].id), p.pins]).toEqual([undefined, []]);
  });
  it('두 명 바꾸기, 빈자리로 옮기기, 통로로는 못 옮김', () => {
    const st = S(2);
    const p = fillSeats(P(2), st, { order: 'id', dir: 'row', from: 'left' })!;
    expect(swapSeats(p, '0-0', '0-1').seats).toEqual({ '0-0': st[1], '0-1': st[0] });
    expect(swapSeats(p, '0-0', '0-7').seats).toEqual({ '0-1': st[1], '0-7': st[0] });
    expect(swapSeats(p, '0-0', '0-2')).toBe(p);
    expect(swapSeats(p, '0-0', '0-0')).toBe(p);
  });
  it('미리 정하기: 다른 자리로 옮기고, 그 자리에 있던 학생은 나온다. 풀면 자리도 빔', () => {
    const [a, b] = S(2);
    let p = pinStudent(pinStudent(P(), '0-0', a), '0-0', b);
    expect([ids(p), p.pins]).toEqual([[b.id], [b.id]]);
    p = pinStudent(p, '1-1', b);
    expect(p.seats).toEqual({ '1-1': b });
    expect(unpinStudent(p, b.id)).toMatchObject({ seats: {}, pins: [] });
    expect(pinStudent(p, '0-2', a)).toBe(p);
  });
});

describe('명단이 바뀌었을 때', () => {
  it('전출 학생 자리는 비우고 전입 학생을 앉힌다. 정식 이름이 같으면 같은 학생', () => {
    const st = S(6);
    const p = fillSeats(P(6), st, { order: 'id', dir: 'row', from: 'left' })!;
    const now = st.slice(1).map((s) => ({ ...s })).concat([{ id: '10428', name: '새별' }]);
    const named = now.map((s) => (s.id === st[1].id ? { ...s, name: '부르는이름', formalName: st[1].name } : s));
    expect(rosterDiff(p, named)).toEqual({ gone: [st[0]], added: [{ id: '10428', name: '새별' }] });
    const r = matchRoster(p, named);
    expect([r.left, r.plan.seats['0-0'].name, r.plan.seats['0-1']]).toEqual([[], '새별', st[1]]);
  });
  it('같은 학번에 다른 학생이 오면 앞 학생으로 보지 않는다', () => {
    const p = fillSeats(P(1), [{ id: '10401', name: '한별' }], RAND)!;
    expect(rosterDiff(p, [{ id: '10401', name: '두별' }])).toMatchObject({ gone: [{ name: '한별' }], added: [{ name: '두별' }] });
  });
  it('빈자리가 모자라면 못 앉은 학생을 알려 준다', () => {
    const p = fillSeats(P(6), S(6), RAND)!;
    expect(matchRoster(p, S(8)).left).toHaveLength(2);
  });
});

describe('보기와 종이', () => {
  it('교탁에서 본 모습은 줄도 칸도 거꾸로', () => {
    expect(shownRows(P(), true)).toEqual([4, 3, 2, 1, 0]);
    expect(shownCols(P(), true)[0]).toBe(7);
    const up = sheetLayout(P());
    const p = P();
    const dn = sheetLayout({ ...p, view: { ...p.view, flip: true } });
    const at = (l: typeof up, k: string): { x: number; y: number } => l.seats.filter((s) => s.cell === k)[0];
    expect(at(up, '0-0').x).toBeLessThan(at(up, '0-7').x);
    expect(at(dn, '0-0').x).toBeGreaterThan(at(dn, '0-7').x);
    expect(at(dn, '0-0').y).toBeGreaterThan(at(dn, '4-0').y);
    expect(up.board.y).toBeLessThan(at(up, '0-0').y);
    expect(dn.board.y).toBeGreaterThan(at(dn, '0-0').y);
  });
  it.each([[1, 1], [5, 8], [7, 4], [20, 20], [1, 20], [20, 1]])('%i줄 %i칸도 종이 밖으로 나가거나 겹치지 않는다', (r, c) => {
    [false, true].forEach((flip) =>
      (['none', 'large'] as const).forEach((ph) => {
        const p = { ...P(), rows: r, cols: c, offCols: [], view: { flip, photo: ph, name: 'id' as const } };
        const l = sheetLayout(p);
        expect(l.seats).toHaveLength(r * c);
        l.seats.concat([{ ...l.board, cell: 'b' }]).forEach((s) => {
          expect(s.w).toBeGreaterThan(0);
          expect(s.h).toBeGreaterThan(0);
          expect(s.x).toBeGreaterThanOrEqual(9.9);
          expect(s.y).toBeGreaterThanOrEqual(9.9);
          expect(s.x + s.w).toBeLessThanOrEqual(PAPER.w - 9.9);
          expect(s.y + s.h).toBeLessThanOrEqual(PAPER.h - 9.9);
        });
        const top = Math.min(...l.seats.map((s) => s.y));
        const bottom = Math.max(...l.seats.map((s) => s.y + s.h));
        expect(flip ? l.board.y >= bottom : l.board.y + l.board.h <= top).toBe(true);
      })
    );
  });
  it('비운 자리와 통로는 종이에도 없다', () => expect(sheetLayout(toggleCell(P(), '4-3')).seats).toHaveLength(29));
  it('사진은 비율 그대로 상자 가운데', () => expect(fitImage(100, 200, { x: 0, y: 0, w: 50, h: 50 })).toEqual({ x: 12.5, y: 0, w: 25, h: 50 }));
  it('이름 모양', () => {
    const s = { id: '10405', name: '한여름' };
    expect([seatLabel(s, 'name'), seatLabel(s, 'id'), seatLabel(s, 'num')]).toEqual([{ main: '한여름' }, { main: '한여름', sub: '10405' }, { main: '5. 한여름' }]);
    expect([dateText('2027-03-02'), dateText('')]).toEqual(['2027. 3. 2.', '']);
  });
  it('PDF: 자리표(xref)가 가리키는 곳이 맞고 그림이 그대로 들어간다', () => {
    const jpg = Uint8Array.from([255, 216, 1, 2, 3, 0, 10, 255, 217]);
    const pdf = jpegPdf(jpg, 2970, 2100, '자리표');
    const t = Buffer.from(pdf).toString('latin1');
    const xref = Number(/startxref\n(\d+)/.exec(t)![1]);
    expect(t.slice(xref, xref + 4)).toBe('xref');
    const offs = t.slice(xref).match(/\d{10} 00000 n/g)!.map((x) => Number(x.slice(0, 10)));
    offs.forEach((o, i) => expect(t.slice(o).indexOf(`${i + 1} 0 obj`)).toBe(0));
    expect(Buffer.from(pdf).indexOf(Buffer.from(jpg))).toBeGreaterThan(0);
    expect(t).toContain('<FEFFC790B9ACD45C>');
    expect(t).toContain(`/Length ${jpg.length} `);
  });
});

describe('내 원드라이브에 저장', () => {
  class Fake {
    public files: { [p: string]: { id: string; eTag: string; value: unknown } } = {};
    public noDrive = false;
    /** 다음 쓰기 직전에 다른 기기가 저장한 것처럼 */
    public race?: () => void;
    private n = 0;
    public put(p: string, value: unknown): { id: string; eTag: string; value: unknown } {
      const old = this.files[p];
      return (this.files[p] = { id: old ? old.id : `i${++this.n}`, eTag: `e${++this.n}`, value: JSON.parse(JSON.stringify(value)) });
    }
    public graph(): Graph {
      const parse = (d: ArrayBuffer): unknown => JSON.parse(new TD().decode(new Uint8Array(d)));
      const byId = (id: string): string => Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
      const cut = (): void => { const f = this.race; this.race = undefined; if (f) f(); };
      return {
        myDriveId: async () => { if (this.noDrive) throw new GraphError(404, 'ResourceNotFound', '없음'); return 'od'; },
        getItemByPath: async (d: string, p: string) => { expect(d).toBe('od'); return this.files[p]; },
        call: async (_m: string, u: string) => this.files[byId(/items\/([^/]+)\//.exec(u)![1])].value,
        replaceContent: async (_d: string, id: string, data: ArrayBuffer, tag?: string) => {
          cut();
          if (tag && this.files[byId(id)].eTag !== tag) throw new GraphError(412, 'x', '충돌');
          return this.put(byId(id), parse(data));
        },
        upload: async (_d: string, p: string, data: ArrayBuffer, how: string) => {
          cut();
          if (how === 'fail' && this.files[p]) throw new GraphError(409, 'x', '있음');
          return this.put(p, parse(data));
        }
      } as unknown as Graph;
    }
  }
  const FILE = `${SAVED_DIR}/자리 배치.json`;
  const filled = (): ISeatPlan => fillSeats(P(), S(27), RAND)!;

  it('저장하고 다시 열면 같은 자리표, 다시 저장하면 덮어쓴다. 사진·계정은 들어가지 않는다', async () => {
    const f = new Fake();
    const g = f.graph();
    const p = filled();
    const r = await saveSeatPlan(g, { ...p, seats: { ...p.seats, '0-0': { ...p.seats['0-0'] } } });
    const back = await loadSeatPlans(g);
    expect(back).toHaveLength(1);
    expect(planText(back[0])).toBe(planText(p));
    await saveSeatPlan(g, { ...r.plan, title: '고침' });
    expect((await loadSeatPlans(g)).map((x) => x.title)).toEqual(['고침']);
    expect(Object.keys(f.files)).toEqual([FILE]);
    expect(JSON.stringify(f.files[FILE].value)).not.toMatch(/@|photo\.|thumb|blob:/);
  });
  it('최근에 저장한 것 먼저, 지우기, 본떠 만든 것은 따로', async () => {
    const g = new Fake().graph();
    const a = filled();
    await saveSeatPlan(g, a, new Date('2027-03-02T00:00:00Z'));
    const b = copyPlan(a, '2027-04-01');
    expect(b.key).not.toBe(a.key);
    await saveSeatPlan(g, b, new Date('2027-04-01T00:00:00Z'));
    expect((await loadSeatPlans(g)).map((x) => x.key)).toEqual([b.key, a.key]);
    expect((await removeSeatPlan(g, b.key)).map((x) => x.key)).toEqual([a.key]);
  });
  it('그사이 다른 기기에서 저장한 자리표를 덮지 않고, 못 읽는 줄도 지우지 않는다', async () => {
    const f = new Fake();
    const other = filled();
    f.put(FILE, { v: 1, items: [{ odd: 1 }] });
    f.race = () => f.put(FILE, { v: 1, items: [{ odd: 1 }, other] });
    const mine = filled();
    await saveSeatPlan(f.graph(), mine);
    const items = (f.files[FILE].value as { items: { key?: string; odd?: number }[] }).items;
    expect(items.map((x) => x.key || x.odd)).toEqual([mine.key, 1, other.key]);
  });
  it('같은 자리표를 다른 기기에서 고쳐 저장했으면 덮지 않고 알리고, 덮어쓰라고 하면 덮는다', async () => {
    const g = new Fake().graph();
    const opened = (await saveSeatPlan(g, filled(), new Date('2027-03-02T00:00:00Z'))).plan;
    await saveSeatPlan(g, swapSeats(opened, '0-0', '0-1'), new Date('2027-03-03T00:00:00Z'));
    const e = await saveSeatPlan(g, { ...opened, title: '늦은 저장' }).catch((x) => x);
    expect(isSeatChanged(e)).toBe(true);
    expect((await loadSeatPlans(g))[0].seats['0-1']).toEqual(opened.seats['0-0']);
    await saveSeatPlan(g, { ...opened, title: '늦은 저장' }, new Date(), true);
    expect((await loadSeatPlans(g))[0].title).toBe('늦은 저장');
  });
  it('원드라이브가 없으면 만드는 법을 알려 주고 다른 곳에 저장하지 않는다', async () => {
    const f = new Fake();
    f.noDrive = true;
    const e = await saveSeatPlan(f.graph(), filled()).catch((x) => x);
    expect(isNoOneDrive(e)).toBe(true);
    expect(f.files).toEqual({});
  });
  it('가득 차면 말없이 버리지 않고 알린다', async () => {
    const f = new Fake();
    f.put(FILE, { v: 1, items: Array.from({ length: SEAT_PLANS_MAX }, () => filled()) });
    await expect(saveSeatPlan(f.graph(), filled())).rejects.toThrow(/지운 뒤 다시/);
  });
  it('테스트 주소는 다른 파일을 쓴다', () => {
    expect(seatFileName()).toBe('자리 배치.json');
    setAppEnv('test');
    expect(seatFileName()).toBe('자리 배치(테스트).json');
  });
  it('깨진 자리표는 읽지 않고, 이상한 칸은 버린다', () => {
    [undefined, 1, {}, { ...P(), rows: 0 }, { ...P(), cols: 'a' }, { ...P(), key: '' }].forEach((x) => expect(readPlan(x)).toBeUndefined());
    const s = { id: '10401', name: '한별' };
    const p = readPlan({ ...P(), seats: { '0-0': s, '1-0': s, '9-9': { id: '10402', name: '두별' }, x: s, '0-2': { id: '10403', name: '세별' }, '0-1': { id: 3 } }, pins: ['10401', 'zzz'], view: undefined })!;
    expect([p.seats, p.pins, p.view]).toEqual([{ '0-0': s }, ['10401'], { flip: false, photo: 'large', name: 'name' }]);
  });
});
