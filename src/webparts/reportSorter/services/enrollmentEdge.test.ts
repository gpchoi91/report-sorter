import * as fs from 'fs';
import * as path from 'path';
import { Graph, GraphError } from './graph';
import {
  EnrollmentStore,
  IEnrollEntry,
  channelHtml,
  dateWarnings,
  entryToCells,
  sameCell,
  sameStoredEntry,
  isoToSerial,
  maskEnrollRow,
  redactRows,
  hiddenFieldsNote,
  missingFields,
  parseInputSheet,
  postToChannel,
  bannerRejected,
  listChannels,
  listMyTeams,
  refillAfterRecheck,
  studentsByName,
  toIso,
  tooLongFields,
  yearEnrollSheet,
  isNoYearSheet
} from './enrollment';
import { enrollChatHtml, enrollRecipients } from './enrollNotify';
import { DEFAULT_CONFIG, enrollHiddenFields, enrollManagerAmbiguous, enrollManagerUnchecked, enrollPrivacy, isEnrollManager } from './config';
import { mergeChanged } from './store';

/** 학적변동 오류 상황 회귀 테스트: 가짜 엑셀(Workbook API)을 메모리에 두고 EnrollmentStore를 돌린다 */

type Cell = string | number | null;
const HEAD = ['구분', '학번', '성명', '생년월일', '전', '현', '전출일자 (자퇴일자)', '전입일자', '세부사유', '나이스 처리여부', '담임교사'];

class FakeBook {
  public sheets: { [name: string]: Cell[][] } = {};
  public prot: {
    [name: string]: { protected: boolean; options: Record<string, unknown> };
  } = {};
  public log: string[] = [];
  /** 요청마다 끼어들기(동시성 재현): (method, path) → Promise */
  public gate?: (op: string) => Promise<void>;
  public failOn: { [op: string]: Error | undefined } = {};
  public delay = 0;
  /** 수식 칸: '시트!행:열(0부터)' → 수식 글자(값은 sheets에 따로) */
  public formulas: { [cell: string]: string } = {};

  constructor(sheetName = '2026학년도 학적변동', headSheet = HEAD) {
    const g: Cell[][] = [];
    g[0] = ['■ 학생 전출입 입력'];
    g[1] = [null, ...headSheet];
    this.sheets[sheetName] = g;
    this.sheets['학적변동 현황'] = [
      [null, '조회 시트'],
      [null, sheetName]
    ];
  }

  /** 행(1부터)에 B~L 값 직접 넣기 */
  public put(sheet: string, row: number, vals: Cell[]): void {
    const g = this.sheets[sheet];
    while (g.length < row) g.push([]);
    g[row - 1] = [null, ...vals];
  }

  public rowVals(sheet: string, row: number): Cell[] {
    return ((this.sheets[sheet][row - 1] || []).slice(1, 12) as Cell[]).concat([]);
  }

  private async tick(op: string): Promise<void> {
    this.log.push(op);
    if (this.delay) await new Promise((resolve) => setTimeout(resolve, this.delay));
    if (this.gate) await this.gate(op);
    const f = this.failOn[op];
    if (f) throw f;
  }

  private sheetOf(path: string): string {
    const m = /worksheets\/([^/?]+)/.exec(path);
    // 경로 조각의 시트 이름은 그대로(작은따옴표를 겹쳐 쓰지 않음, E-37)
    return m ? decodeURIComponent(m[1]) : '';
  }

  public async resolveShare(): Promise<{
    id: string;
    driveId: string;
    webUrl: string;
  }> {
    return { id: 'i1', driveId: 'd1', webUrl: 'https://x/f' };
  }

  /** 세션 없이 읽으면 쓰기가 늦게 보이는 엑셀 재현: 세션 없는 줄 읽기는 처음 상태(빈 줄)를 본다 */
  public staleWithoutSession = false;
  /** 세션 만들기 실패 재현 */
  public noSession = false;
  public sessions: string[] = [];
  public closed: string[] = [];
  /** 세션 없이 쓴 칸(읽기에 안 보임) */
  private hiddenRows = new Set<string>();

  public async call(
    method: string,
    path: string,
    body?: { values?: Cell[][]; options?: Record<string, unknown> },
    headers?: Record<string, string>
  ): Promise<unknown> {
    const sid = headers && headers['workbook-session-id'];
    if (/workbook\/createSession$/.test(path)) {
      if (this.noSession) throw new GraphError(403, 'denied');
      const id = 's' + (this.sessions.length + 1);
      this.sessions.push(id);
      return { id };
    }
    if (/workbook\/closeSession$/.test(path)) {
      this.closed.push(sid || '');
      return undefined;
    }
    if (path.indexOf('/shares/') === 0)
      return {
        id: 'i1',
        webUrl: 'https://x/f',
        parentReference: { driveId: 'd1' }
      };
    if (/\/items\/i1\?\$select=webUrl/.test(path)) return { webUrl: 'https://x/f' };
    if (/workbook\/worksheets\?/.test(path)) return { value: Object.keys(this.sheets).map((name) => ({ name })) };
    const sh = this.sheetOf(path);
    if (/usedRange/.test(path)) {
      await this.tick('used');
      const g = this.sheets[sh];
      let last = 0;
      g.forEach((r, i) => {
        if (r && r.some((c) => c !== null && c !== undefined && c !== '')) last = i + 1;
      });
      const startRow = sh === '학적변동 현황' ? 1 : 2;
      const vals: Cell[][] = [];
      for (let r = startRow; r <= last; r++) vals.push((g[r - 1] || []).slice(1, 15).map((c) => (c === undefined ? null : c)));
      return {
        address: `'${sh}'!B${startRow}:O${last}`,
        values: vals,
        text: vals.map((r) => r.map((c) => (c === null ? '' : String(c))))
      };
    }
    if (/\/protection\/unprotect/.test(path)) {
      await this.tick('unprotect');
      if (!this.prot[sh] || !this.prot[sh].protected) throw new GraphError(400, 'InvalidOperation: The sheet is not protected', 'InvalidOperation');
      this.prot[sh].protected = false;
      return undefined;
    }
    if (/\/protection\/protect/.test(path)) {
      await this.tick('protect');
      this.prot[sh] = {
        protected: true,
        options: (body && body.options) || {}
      };
      return undefined;
    }
    if (/\/protection$/.test(path)) {
      await this.tick('getProtection');
      return this.prot[sh] || { protected: false };
    }
    const m = /range\(address='([A-Z]+)(\d+):([A-Z]+)(\d+)'\)/.exec(path);
    if (m) {
      const row = +m[2];
      const c0 = m[1].charCodeAt(0) - 65;
      const c1 = m[3].charCodeAt(0) - 65;
      if (method === 'GET') {
        await this.tick('readRow');
        const r = !sid && this.hiddenRows.has(`${sh}!${row}`) ? [] : this.sheets[sh][row - 1] || [];
        const out: Cell[] = [];
        const fs: Cell[] = [];
        for (let c = c0; c <= c1; c++) {
          out.push(r[c] === undefined ? '' : r[c]);
          const f = this.formulas[`${sh}!${row}:${c}`];
          fs.push(f !== undefined ? f : r[c] === undefined ? '' : r[c]);
        }
        return /formulas/.test(path) ? { values: [out], formulas: [fs] } : { values: [out] };
      }
      await this.tick('write');
      if (this.prot[sh] && this.prot[sh].protected)
        throw new GraphError(403, 'The cell or chart you are trying to change is on a protected sheet', 'AccessDenied');
      const g = this.sheets[sh];
      while (g.length < row) g.push([]);
      const r = (g[row - 1] = g[row - 1] || []);
      const vals = (body && body.values && body.values[0]) || [];
      if (this.staleWithoutSession && !sid) this.hiddenRows.add(`${sh}!${row}`);
      for (let c = c0; c <= c1; c++) {
        r[c] = vals[c - c0] as Cell;
        delete this.formulas[`${sh}!${row}:${c}`];
      }
      return undefined;
    }
    throw new Error('FakeBook: 모르는 요청 ' + method + ' ' + path);
  }
}

const mk = (b: FakeBook): EnrollmentStore => new EnrollmentStore(b as unknown as Graph, 'https://x/share');
const ent = (o: Partial<IEnrollEntry>): IEnrollEntry => ({
  kind: '전입',
  id: '10307',
  name: '신입생',
  birth: '2010-01-02',
  from: '동화고',
  to: '대진고',
  outDate: '',
  inDate: '2026-03-03',
  reason: '',
  neis: '',
  teacher: '김담임',
  ...o
});
const SHEET = '2026학년도 학적변동';

describe('학적변동 오류 상황: 중복·동시성', () => {
  it('01 같은 학생 같은 날 두 번 입력: 저장소 수준에서는 막지 않고 두 줄이 생긴다(화면은 확인창만 띄움)', async () => {
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    const r1 = await s.add(ent({}));
    const r2 = await s.add(ent({}));
    expect(r1).toBe(3);
    expect(r2).toBe(4);
    expect(s.book!.rows.filter((r) => r.id === '10307').length).toBe(2);
  });

  it('02 두 교사가 동시에 add: 같은 빈 줄에 겹쳐 써도 쓴 뒤 다시 읽어 확인하고 다음 줄로 옮긴다', async () => {
    const b = new FakeBook();
    b.delay = 5;
    const a = mk(b);
    const c = mk(b);
    await a.load();
    await c.load();
    await Promise.all([a.add(ent({ id: '10301', name: 'A학생' })), c.add(ent({ id: '10302', name: 'B학생' }))]);
    const names = [3, 4].map((r) => b.rowVals(SHEET, r)[2]);
    expect(names.sort()).toEqual(['A학생', 'B학생']);
  });

  it('02-1 엑셀이 세션 없는 쓰기를 늦게 보여 줘도 세션으로 써서 한 번 누르면 한 줄만(1.90.1)', async () => {
    const b = new FakeBook();
    b.staleWithoutSession = true;
    const s = mk(b);
    s.readbackWait = 1;
    await s.load();
    const row = await s.add(ent({ id: '10430', name: '테스트3' }));
    expect(row).toBe(3);
    const named = [3, 4, 5, 6, 7].filter((r) => b.rowVals(SHEET, r)[2] === '테스트3');
    expect(named).toEqual([3]);
    expect(b.sessions).toEqual(['s1']);
    expect(b.closed).toEqual(['s1']);
  });

  it('02-2 세션을 못 열고 쓴 줄이 계속 빈 줄로 보여도 다른 줄에 또 쓰지 않고 확인해 달라는 경고만 남긴다', async () => {
    const b = new FakeBook();
    b.staleWithoutSession = true;
    b.noSession = true;
    const s = mk(b);
    s.readbackWait = 1;
    await s.load();
    expect(await s.add(ent({ id: '10430', name: '테스트3' }))).toBe(3);
    expect(s.takeWarnings().join()).toMatch(/3행에 썼지만 저장됐는지 바로 확인하지 못했습니다/);
    const named = [3, 4, 5, 6, 7].filter((r) => b.rowVals(SHEET, r)[2] === '테스트3');
    expect(named).toEqual([3]);
  });

  it('02-3 쓴 줄이 덜 반영돼 일부 칸만 보여도(구분만) 남의 줄로 보지 않는다', async () => {
    const b = new FakeBook();
    const s = mk(b);
    s.readbackWait = 1;
    await s.load();
    let reads = 0;
    b.gate = async (op) => {
      // 쓴 뒤 첫 다시 읽기에서는 학번·성명이 아직 안 보이는 것처럼
      if (op === 'readRow' && ++reads === 2) {
        const r = b.sheets[SHEET][2];
        if (r) {
          const keep = [r[2], r[3]];
          r[2] = null;
          r[3] = null;
          setTimeout(() => {
            r[2] = keep[0];
            r[3] = keep[1];
          }, 0);
        }
      }
    };
    expect(await s.add(ent({ id: '10430', name: '테스트3' }))).toBe(3);
    expect([3, 4, 5].filter((r) => b.rowVals(SHEET, r)[2] === '테스트3')).toEqual([3]);
  });

  it('03 같은 화면에서 저장 버튼을 빠르게 두 번(add 동시 호출): 차례로 써서 두 명 모두 남는다', async () => {
    const b = new FakeBook();
    b.delay = 5;
    const s = mk(b);
    await s.load();
    const rows = await Promise.all([s.add(ent({ name: '첫째' })), s.add(ent({ id: '10308', name: '둘째' }))]);
    expect(rows[0]).not.toBe(rows[1]);
    expect([3, 4].map((r) => b.rowVals(SHEET, r)[2]).sort()).toEqual(['둘째', '첫째']);
  });

  it('04 불러온 뒤 다른 교사가 21줄 넘게 추가했어도 남의 줄을 덮어쓰지 않고 다음 빈 줄에 쓴다', async () => {
    const b = new FakeBook();
    const mine = mk(b);
    await mine.load();
    for (let i = 0; i < 25; i++) b.put(SHEET, 3 + i, ['전입', 10300 + i + 1, '다른이' + i, null, null, '대진고', null, 46084, null, null, null]);
    const row = await mine.add(ent({ name: '내학생' }));
    expect(row).toBe(28);
    expect(b.rowVals(SHEET, 27)[2]).toBe('다른이24');
  });

  it('05 남이 같은 줄의 다른 칸을 고쳤으면 예전 화면으로 저장할 때 "그사이 바뀌었습니다"로 막는다(모든 칸 비교)', async () => {
    const b = new FakeBook();
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상']);
    const a = mk(b);
    const c = mk(b);
    await a.load();
    await c.load();
    const oldA = a.book!.rows[0];
    // 교사 C가 나이스 완료로 바꿈
    await c.update(c.book!.rows[0], { ...c.book!.rows[0], neis: '완료' });
    // 교사 A는 사유만 고쳐 저장(예전 화면 기준)
    await expect(a.update(oldA, { ...oldA, reason: '유학' })).rejects.toThrow(/그사이/);
    expect(b.rowVals(SHEET, 3)[9]).toBe('완료');
  });

  it('05b 나이스 표시는 그 칸 하나만 쓴다(다른 칸은 다시 쓰지 않음)', async () => {
    const b = new FakeBook();
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상']);
    const s = mk(b);
    await s.load();
    b.log = [];
    const writes: string[] = [];
    const orig = b.call.bind(b);
    b.call = (m: string, p: string, body?: never) => {
      if (m === 'PATCH') writes.push(p);
      return orig(m, p, body);
    };
    await s.setNeis(s.book!.rows[0], '완료');
    expect(writes.length).toBe(1);
    expect(writes[0]).toContain("range(address='K3:K3')");
    expect(b.rowVals(SHEET, 3)[9]).toBe('완료');
    expect(s.book!.rows[0].neis).toBe('완료');
  });

  it('05c 나이스 표시도 남이 그 줄을 고쳤으면 막는다', async () => {
    const b = new FakeBook();
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상']);
    const s = mk(b);
    await s.load();
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '유학', null, '남하상']);
    await expect(s.setNeis(s.book!.rows[0], '완료')).rejects.toThrow(/그사이/);
  });

  it('06 남이 고친 줄을 내가 예전 화면에서 지우려 하면 막는다', async () => {
    const b = new FakeBook();
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상']);
    const a = mk(b);
    const c = mk(b);
    await a.load();
    await c.load();
    const oldA = a.book!.rows[0];
    await c.update(c.book!.rows[0], {
      ...c.book!.rows[0],
      neis: '완료',
      reason: '재확인 필요'
    });
    await expect(a.update(oldA, undefined)).rejects.toThrow();
  });
});

describe('학적변동 오류 상황: 시트 보호', () => {
  it('07 보호 풀기 실패(권한): 아무것도 쓰지 않고 한국어 안내로 실패', async () => {
    const b = new FakeBook();
    b.prot[SHEET] = { protected: true, options: { allowFormatCells: true } };
    b.failOn.unprotect = new GraphError(403, 'Forbidden', 'AccessDenied');
    const s = mk(b);
    await s.load();
    await expect(s.add(ent({}))).rejects.toThrow(/보호되어 있어 쓸 수 없습니다/);
    await expect(s.add(ent({}))).rejects.not.toThrow(/Forbidden/);
    expect(b.log).not.toContain('write');
  });

  it('08 보호 풀고 쓰고 다시 보호: 옵션 유지', async () => {
    const b = new FakeBook();
    b.prot[SHEET] = { protected: true, options: { allowFormatCells: true } };
    const s = mk(b);
    await s.load();
    await s.add(ent({}));
    expect(b.prot[SHEET].protected).toBe(true);
    expect(b.prot[SHEET].options).toEqual({ allowFormatCells: true });
  });

  it('09 다시 보호 걸기가 실패하면 기록은 그대로 두고 "보호를 다시 걸어 주세요" 경고를 남긴다', async () => {
    const b = new FakeBook();
    b.prot[SHEET] = { protected: true, options: {} };
    b.failOn.protect = new GraphError(423, 'locked', 'ResourceLocked');
    const s = mk(b);
    await s.load();
    await s.add(ent({}));
    expect(b.rowVals(SHEET, 3)[2]).toBe('신입생');
    const w = s.takeWarnings();
    expect(w.join()).toMatch(/보호를 다시 걸지 못했습니다/);
    expect(s.takeWarnings()).toEqual([]);
  });

  it('10 쓰기가 잠김(423)으로 실패해도 보호는 복구한다', async () => {
    const b = new FakeBook();
    b.prot[SHEET] = { protected: true, options: {} };
    b.failOn.write = new GraphError(423, 'The resource is locked', 'ResourceLocked');
    const s = mk(b);
    await s.load();
    await expect(s.add(ent({}))).rejects.toThrow();
    expect(b.prot[SHEET].protected).toBe(true);
  });

  it('11 두 교사가 동시에 보호 시트에 쓰기: 둘 다 다른 줄에 기록되고 시트는 다시 보호된다', async () => {
    const b = new FakeBook();
    b.prot[SHEET] = { protected: true, options: {} };
    b.delay = 5;
    const a = mk(b);
    const c = mk(b);
    await a.load();
    await c.load();
    const res = await Promise.all([
      a.add(ent({ id: '10301', name: 'A학생' })).then(
        () => 'ok',
        (e: Error) => e.message
      ),
      c.add(ent({ id: '10302', name: 'B학생' })).then(
        () => 'ok',
        (e: Error) => e.message
      )
    ]);
    expect(res).toEqual(['ok', 'ok']);
    expect([3, 4].map((r) => b.rowVals(SHEET, r)[2]).sort()).toEqual(['A학생', 'B학생']);
    expect(b.prot[SHEET].protected).toBe(true);
  });
});

describe('학적변동 오류 상황: 시트·날짜·열', () => {
  it('12 시트에 나이스 처리여부 열이 없으면 알려 준다(불러올 때 빠진 열 목록, 저장 뒤 경고, 나이스 표시는 오류)', async () => {
    const head = HEAD.filter((h) => h !== '나이스 처리여부');
    const b = new FakeBook(SHEET, head);
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', '남하상']);
    const s = mk(b);
    await s.load();
    expect(s.book!.missingCols).toEqual(['neis']);
    const r = s.book!.rows[0];
    await s.update(r, { ...r, neis: '완료' });
    expect(s.takeWarnings().join()).toMatch(/'나이스 처리여부' 열이 없어/);
    await expect(s.setNeis(s.book!.rows[0], '완료')).rejects.toThrow(/열이 없어/);
  });

  it('13 입력표 사이에 모르는 열(예: 비고)이 끼어 있어도 그 칸은 건드리지 않는다', async () => {
    const cells = entryToCells(ent({}), { kind: 1, id: 2, name: 4 }, 1, 4);
    expect(cells[2]).toBeNull();
    const head = ['구분', '학번', '성명', '비고', ...HEAD.slice(3)];
    const b = new FakeBook(SHEET, head);
    b.put(SHEET, 3, ['전출', 20102, '김파상', '메모=남김', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상']);
    const s = mk(b);
    await s.load();
    const r = s.book!.rows[0];
    await s.update(r, { ...r, reason: '유학' });
    const row = b.rowVals(SHEET, 3);
    expect(row[3]).toBe('메모=남김');
    expect(row[9]).toBe('유학');
    // [1회차 C8] 줄 지우기는 그 줄 전체(모르는 열 포함)를 비운다: 남은 비고가 다음 학생 줄에 붙지 않게
    await s.update(s.book!.rows[0], undefined);
    expect(b.rowVals(SHEET, 3)[3]).toBe('');
    expect(b.rowVals(SHEET, 3)[2]).toBe('');
    const again = await s.add(ent({ name: '새학생' }));
    expect(again).toBe(3);
    expect(b.rowVals(SHEET, 3)[3]).toBe('');
  });

  it('14 존재하지 않는 날짜(2026.02.30.)는 다른 날로 바꾸지 않고 글자 그대로 쓰며 경고한다', () => {
    const iso = toIso('2026.02.30.');
    expect(iso).toBe('2026-02-30');
    expect(isNaN(isoToSerial(iso))).toBe(true);
    const cells = entryToCells(ent({ inDate: iso }), { inDate: 7 }, 1, 11);
    expect(cells[6]).toBe('2026.02.30.');
    expect(dateWarnings(ent({ inDate: iso }), SHEET, '2026-03-10').join()).toMatch(/없는 날짜/);
    expect(isoToSerial('2028-02-29')).toBe(isoToSerial('2028-03-01') - 1);
  });

  it('15 시간이 붙은 날짜 일련번호(46084.6 = 3/3 오후)는 반올림되어 다음 날로 읽힌다', () => {
    expect(toIso(46084.6)).toBe('2026-03-03');
  });

  it('16 날짜 형식 변형은 그대로 읽고, 미래·학년도 밖·순서는 경고만(막지 않음)', () => {
    expect(toIso('26.3.3')).toBe('26.3.3'); // 글자 그대로
    expect(toIso(500)).toBe(''); // 일련번호 1000 이하는 날짜로 보지 않음(현재 동작)
    expect(toIso('2099-01-01')).toBe('2099-01-01');
    expect(missingFields(ent({ inDate: '2099-01-01' }))).toEqual([]);
    expect(dateWarnings(ent({ inDate: '2099-01-01' }), SHEET, '2026-03-10').join()).toMatch(/30일 넘게 뒤/);
    expect(dateWarnings(ent({ inDate: '2027-03-02' }), SHEET, '2027-03-05').join()).toMatch(/학년도.*밖/);
    expect(dateWarnings(ent({ inDate: '2027-02-28' }), SHEET, '2027-03-05')).toEqual([]);
    expect(dateWarnings(ent({ birth: '2030-01-01' }), SHEET, '2026-03-10').join()).toMatch(/생년월일/);
    expect(dateWarnings(ent({ outDate: '2026-04-01', inDate: '2026-03-03' }), SHEET, '2026-04-02').join()).toMatch(/전출일자가 전입일자보다 뒤/);
    expect(dateWarnings(ent({}), SHEET, '2026-03-10')).toEqual([]);
  });

  it('17 구분이 비었거나 오타인 줄(엑셀에서 직접 입력)은 분홍(빠진 항목) 표시가 안 된다', () => {
    expect(missingFields(ent({ kind: '' }))).toContain('kind');
    expect(missingFields(ent({ kind: '전입생' }))).toContain('kind');
    expect(missingFields(ent({}))).not.toContain('kind');
  });

  it("18 세부사유: 너무 긴 글은 쓰기 전에 막고, =로 시작하면 앞에 ' 를 붙여 글자로 쓴다", async () => {
    const long = '가'.repeat(40000);
    expect(tooLongFields(ent({ reason: long }))).toEqual(['reason']);
    expect(tooLongFields(ent({ reason: '가'.repeat(32766) }))).toEqual([]);
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    await expect(s.add(ent({ reason: long }))).rejects.toThrow(/너무 깁니다/);
    expect(b.log).not.toContain('write');
    expect(entryToCells(ent({ reason: '=HYPERLINK("http://x","a")' }), { reason: 8 }, 1, 11)[7]).toBe('\'=HYPERLINK("http://x","a")');
    expect(entryToCells(ent({ reason: '-사유' }), { reason: 8 }, 1, 11)[7]).toBe("'-사유");
    expect(entryToCells(ent({ reason: '줄1\n줄2' }), { reason: 8 }, 1, 11)[7]).toBe('줄1\n줄2');
  });

  it('19 빈 엑셀·머리글만 있는 시트', async () => {
    const b = new FakeBook();
    const s = mk(b);
    const book = await s.load();
    expect(book.rows).toEqual([]);
    const e = new FakeBook();
    e.sheets[SHEET] = [[null, '아무 내용']];
    await expect(mk(e).load()).rejects.toThrow(/머리글을 찾지 못했습니다/);
  });

  it('20 학년도 시트 고르기: 현황 시트가 가리키는 시트가 우선, 없으면 가장 최근 학년도(날짜와 비교하지 않음)', async () => {
    const b = new FakeBook();
    b.sheets['2027학년도 학적변동'] = b.sheets[SHEET].map((r) => r.slice());
    const s = mk(b);
    expect((await s.load()).sheet).toBe(SHEET); // 현황 시트 J3가 2026을 가리킴
    b.sheets['학적변동 현황'] = [
      [null, '조회 시트'],
      [null, '없는시트']
    ];
    expect((await mk(b).load()).sheet).toBe('2027학년도 학적변동');
  });

  it('21 입력표 끝까지 차면 안내(E-36 뒤로는 쓴 끝에서 100줄 더 늘어나므로 끝을 줄여 시험)', async () => {
    const b = new FakeBook();
    for (let r = 3; r <= 300; r++) b.put(SHEET, r, ['전입', 10101, 'x' + r, null, null, null, null, 46084]);
    const s = mk(b);
    const book = await s.load();
    book.lastRow = 300;
    await expect(s.add(ent({}))).rejects.toThrow(/가득 찼습니다/);
  });

  it('22 이름 찾기는 공백과 영문 대소문자를 무시한다(Tom Lee = tom lee)', () => {
    const st = [
      { grade: 1, cls: 1, num: 1, name: '김 나온' },
      { grade: 1, cls: 2, num: 3, name: '김나온' },
      { grade: 2, cls: 1, num: 4, name: 'Tom Lee' }
    ] as never;
    expect(studentsByName(st, '김나온').length).toBe(2);
    expect(studentsByName(st, 'tom lee').length).toBe(1);
  });

  it('23 줄을 지운 뒤(빈 줄) 다시 추가하면 그 빈 줄을 재사용(순서가 날짜순이 아니게 됨, 현재 동작)', async () => {
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    const r1 = await s.add(ent({ name: 'a' }));
    await s.add(ent({ id: '10308', name: 'b' }));
    await s.update(s.book!.rows[0], undefined);
    const r3 = await s.add(ent({ id: '10309', name: 'c' }));
    expect(r3).toBe(r1);
  });
});

describe('학적변동 오류 상황: 채널·1:1 알림', () => {
  const ch = { teamId: 't', channelId: 'c', teamName: 'T', channelName: 'C' };
  const fakeGraph = (script: (n: number, body: Record<string, unknown>) => void): { g: Graph; bodies: Record<string, unknown>[] } => {
    const bodies: Record<string, unknown>[] = [];
    const g = {
      call: async (_m: string, _p: string, body: Record<string, unknown>): Promise<void> => {
        bodies.push(body);
        script(bodies.length, body);
      }
    } as unknown as Graph;
    return { g, bodies };
  };

  it('24 배너 형식 400 거절이 두 번 오면 일반 게시로 내려간다', async () => {
    const { g } = fakeGraph((n) => {
      if (n <= 2) throw new GraphError(400, 'bad banner');
    });
    const img = {
      base64: 'AAAA',
      contentType: 'image/jpeg',
      width: 10,
      height: 10
    };
    expect(await postToChannel(g, ch, '<p>x</p>', { title: '제목', image: img })).toBe('plain');
  });

  it('25 제목 없이 배경 그림만 있으면 그림 없이 일반 게시로 올린다(화면이 "제목을 적어 주세요"로 미리 안내, 현재 동작 기록)', async () => {
    const { g, bodies } = fakeGraph(() => undefined);
    const img = {
      base64: 'AAAA',
      contentType: 'image/jpeg',
      width: 10,
      height: 10
    };
    expect(await postToChannel(g, ch, '<p>x</p>', { title: undefined, image: img })).toBe('plain');
    expect(JSON.stringify(bodies[0])).not.toContain('hostedContents');
  });

  it('26 429·403·404는 400처럼 형식을 낮춰 다시 시도하지 않고 바로 오류', async () => {
    const { g, bodies } = fakeGraph(() => {
      throw new GraphError(404, 'NotFound');
    });
    await expect(postToChannel(g, ch, '<p>x</p>', { title: '제목' })).rejects.toThrow();
    expect(bodies.length).toBe(1);
  });

  it('27 채널 글에는 학생 이름이 없고, 머리말·덧붙임은 이스케이프된다', () => {
    const h = channelHtml({
      head: '<b>x</b> & "y"',
      entries: [ent({ name: '홍길동' })],
      extra: '줄1\n<script>',
      appName: '앱',
      appLink: 'https://x/?a=1&b=2'
    });
    expect(h).not.toContain('홍길동');
    expect(h).not.toContain('<script>');
    expect(h).toContain('줄1<br>');
    expect(h).toContain('a=1&amp;b=2');
  });

  it('28 같은 선생님이 한 학생은 담임, 다른 학생은 교과로 걸리면 1:1 알림이 두 통(이메일 키 vs 이름 키)', () => {
    const homerooms = [
      { grade: 2, cls: 3, teacherName: '김담임', teacherEmail: 'kim@x.kr' },
      { grade: 1, cls: 1, teacherName: '박일반', teacherEmail: 'park@x.kr' }
    ] as never;
    const course = {
      key: 'c',
      grade: 1,
      block: 'B',
      section: 1,
      subject: '화작',
      short: '화작',
      teacher: '김담임',
      room: '',
      course: '',
      remark: '',
      students: []
    };
    const tt = {
      byId: { '10101': { id: '10101', courses: [course] } }
    } as never;
    const r = enrollRecipients([ent({ kind: '전출', id: '20301', name: '갑' }), ent({ kind: '전출', id: '10101', name: '을' })], homerooms, tt);
    expect(r.filter((x) => x.name === '김담임').length).toBe(1);
    const kim = r.find((x) => x.name === '김담임')!;
    expect(kim.email).toBe('kim@x.kr');
    expect(kim.items.length).toBe(2);
  });

  it('28b 이메일이 다른 동명이인 담임은 합치지 않는다', () => {
    const homerooms = [
      { grade: 2, cls: 3, teacherName: '김담임', teacherEmail: 'kim@x.kr' },
      { grade: 1, cls: 1, teacherName: '김담임', teacherEmail: 'kim2@x.kr' }
    ] as never;
    const r = enrollRecipients([ent({ kind: '전출', id: '20301', name: '갑' }), ent({ kind: '전출', id: '10101', name: '을' })], homerooms, {
      byId: {}
    } as never);
    expect(r.length).toBe(2);
  });

  it('29 전입생(수업 명단 없음)·담임 명단에 없는 반이면 받는 사람이 비어 있다(화면은 "찾지 못했습니다" 안내)', () => {
    const r = enrollRecipients([ent({ id: '30915' })], [] as never, { byId: {} } as never);
    expect(r).toEqual([]);
  });

  it('30 1:1 채팅 본문의 학생 이름·사유는 이스케이프', () => {
    const html = enrollChatHtml(
      {
        name: '김담임',
        items: [{ entry: ent({ name: '<i>x</i>', kind: '전입' }), why: '담임' }]
      },
      { appName: '앱', byName: '나', extra: '<b>' }
    );
    expect(html).not.toContain('<i>x</i>');
  });

  it('31 이름만 적힌 담당자: 담임 명단에서 그 이름의 이메일을 알면 이메일로 비교한다(동명이인 막기)', () => {
    const me = {
      id: 'u',
      displayName: '김철수(수학)',
      mail: 'other.kim@x.kr',
      userPrincipalName: 'other.kim@x.kr'
    };
    const settings = { enrollment: { managers: [{ name: '김철수' }] } };
    const hr = [{ grade: 1, cls: 1, teacherName: '김철수', teacherEmail: 'kim@x.kr' }];
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, homerooms: hr } as never, '김철수')).toBe(false);
    // (2회차 I3: 교사 명단을 읽은 뒤에만 이름만 적힌 담당자를 인정)
    expect(isEnrollManager(DEFAULT_CONFIG, { me: { ...me, mail: 'KIM@x.kr' }, settings, homerooms: hr, teachers: [] } as never, '김철수')).toBe(true);
    // 같은 이름이 둘이면 누구인지 알 수 없어 통과시키지 않는다
    const two = [
      ...hr,
      {
        grade: 1,
        cls: 2,
        teacherName: '김철수',
        teacherEmail: 'other.kim@x.kr'
      }
    ];
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, homerooms: two } as never, '김철수')).toBe(false);
    // 이메일을 알 수 없으면 이름으로(현재 동작): 관리자가 이메일로 지정하면 해결
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, teachers: [] } as never, '김철수')).toBe(true);
    expect(
      isEnrollManager(
        DEFAULT_CONFIG,
        {
          me,
          settings: {
            enrollment: { managers: [{ name: '김철수', email: 'kim@x.kr' }] }
          }
        } as never,
        '김철수'
      )
    ).toBe(false);
  });
});

describe('학적변동 오류 상황: 읽기 전용 확인', () => {
  it('32 parseInputSheet: 병합 셀(머리글 한 칸만 값)·빈 줄 사이 데이터', () => {
    const v: Cell[][] = [
      ['구분', '학번', '성명', '생년월일'],
      ['전입', 10101, '가', 40000],
      [null, null, null, null],
      ['전출', 20101, '나', 40001]
    ];
    const p = parseInputSheet(v, 2, 1);
    expect(p.rows.map((r) => r.row)).toEqual([3, 5]);
  });
});

describe('[1회차] 학적변동 빈 줄·줄 지우기·담당자·비교(I5·C8·C17·C20)', () => {
  it('I5 앱이 아는 칸(세부사유) 또는 모르는 열(비고)에만 값이 있는 줄은 빈 줄로 보지 않고 건너뛴다', async () => {
    const head = [...HEAD, '비고'];
    const b = new FakeBook(SHEET, head);
    // 3행: 세부사유만(담당자가 먼저 메모), 4행: 비고(L 뒤 M열)만, 5행: 빈 줄
    b.put(SHEET, 3, [null, null, null, null, null, null, null, null, '메모만', null, null, null]);
    b.put(SHEET, 4, [null, null, null, null, null, null, null, null, null, null, null, '비고만']);
    const s = mk(b);
    await s.load();
    const row = await s.add(ent({ name: '새학생' }));
    expect(row).toBe(5);
    expect(b.rowVals(SHEET, 3)[8]).toBe('메모만');
    expect((b.sheets[SHEET][3] || [])[12]).toBe('비고만');
  });

  it('C8 머리글 뒤쪽 모르는 열(비고)도 줄 지우기에서 함께 비운다', async () => {
    const head = [...HEAD, '비고'];
    const b = new FakeBook(SHEET, head);
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상', '전화 상담']);
    const s = mk(b);
    await s.load();
    await s.update(s.book!.rows[0], undefined);
    expect(b.sheets[SHEET][2].slice(1, 13).every((v) => v === '' || v === null || v === undefined)).toBe(true);
  });

  it('C20 엑셀이 모양을 바꿔 저장한 숫자·날짜는 같은 값으로 본다(방금 저장한 줄을 바로 고쳐도 막히지 않음)', async () => {
    expect(sameCell('1.0', '1')).toBe(true);
    expect(sameCell(1, '1')).toBe(true);
    expect(sameCell('46083', '2026-03-02')).toBe(true);
    expect(sameCell('2026.3.2.', '2026-03-02')).toBe(true);
    expect(sameCell('46083', '3/2')).toBe(true);
    expect(sameCell('46083', '3/3')).toBe(false);
    expect(sameCell('유학', '유학 ')).toBe(true);
    expect(sameCell('유학', '이민')).toBe(false);
    expect(sameStoredEntry({ reason: '46083', id: '10307' }, { reason: '3/2', id: '10307' }, ['reason', 'id'])).toBe(true);
    // 저장소 흐름: 사유에 '3/2'를 적어 저장 → 엑셀이 날짜(일련번호)로 바꿔 둠 → 바로 고치기
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    const row = await s.add(ent({ reason: '3/2' }));
    b.sheets[SHEET][row - 1][9] = 46083;
    const cur = s.book!.rows.find((r) => r.row === row)!;
    await expect(s.update(cur, { ...cur, neis: '완료' })).resolves.toBeUndefined();
    // 실제로 다른 값으로 바뀌었으면 여전히 막는다
    b.sheets[SHEET][row - 1][9] = '유학';
    await expect(s.update({ ...cur, neis: '완료' }, { ...cur, neis: '' })).rejects.toThrow(/그사이/);
  });

  it('C17 이름만 적힌 담당자: 담임 명단 + 교사 명단에서 한 분이면 이메일 비교, 여럿이면 막고 관리자 안내, 명단에 없으면 이름 비교', () => {
    const me = { id: 'u', displayName: '박교무', mail: 'park@x.kr', userPrincipalName: 'park@x.kr' };
    const settings = { enrollment: { managers: [{ name: '박교무' }] } };
    // 비담임 담당자(교사 명단에만 있음)는 막히지 않는다
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, homerooms: [], teachers: [{ name: '박교무', email: 'park@x.kr' }] } as never, '박교무')).toBe(true);
    // 같은 이름의 담임(다른 이메일)만 있고 교사 명단은 아직 못 읽음: 그 담임 이메일과 비교(통과 안 됨)
    const hr = [{ teacherName: '박교무', teacherEmail: 'park2@x.kr' }];
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, homerooms: hr } as never, '박교무')).toBe(false);
    // 교사 명단에 두 분 → 여럿이라 통과 안 됨 + 관리자 안내 대상
    const both = { me, settings, homerooms: hr, teachers: [{ name: '박교무(국어)', email: 'park@x.kr' }] };
    expect(isEnrollManager(DEFAULT_CONFIG, both as never, '박교무')).toBe(false);
    expect(enrollManagerAmbiguous(both as never)).toEqual(['박교무']);
    // 명단 어디에도 없으면 이름 비교
    expect(isEnrollManager(DEFAULT_CONFIG, { me, settings, homerooms: [], teachers: [] } as never, '박교무')).toBe(true);
    expect(enrollManagerAmbiguous({ me, settings, homerooms: [], teachers: [{ name: '박교무', email: 'park@x.kr' }] } as never)).toEqual([]);
  });
});

describe('[2회차] 학적변동 줄 범위·수식 칸(C5)', () => {
  // B~L 아는 칸, M 머리글 빈 열, N '연번'(수식 =ROW()-2 가 300행까지 채워진 열)
  const head = [...HEAD, '', '연번'];
  const withSerial = (b: FakeBook, rows: number[]): void => {
    for (const row of rows) {
      const g = b.sheets[SHEET];
      while (g.length < row) g.push([]);
      const r = (g[row - 1] = g[row - 1] || []);
      r[13] = row - 2;
      b.formulas[`${SHEET}!${row}:13`] = '=ROW()-2';
    }
  };

  it('C5 수식만 든 줄(연번)과 머리글이 빈 열의 값은 빈 줄 판정에서 무시한다(입력표가 가득 찼다고 막히지 않음)', async () => {
    const b = new FakeBook(SHEET, head);
    withSerial(b, [3, 4, 5]);
    // 4행: 머리글이 빈 M열에만 메모(줄 범위 밖)
    b.put(SHEET, 4, [null, null, null, null, null, null, null, null, null, null, null, '줄 밖 메모']);
    b.sheets[SHEET][3][13] = 2;
    b.formulas[`${SHEET}!4:13`] = '=ROW()-2';
    const s = mk(b);
    await s.load();
    const row = await s.add(ent({ name: '새학생' }));
    expect(row).toBe(3);
    // 수식 칸은 그대로
    expect(b.formulas[`${SHEET}!3:13`]).toBe('=ROW()-2');
    const row2 = await s.add(ent({ name: '둘째' }));
    expect(row2).toBe(4);
  });

  it('C5 줄 지우기는 수식 칸과 머리글이 빈 열을 건드리지 않고 나머지 줄 범위만 비운다', async () => {
    const b = new FakeBook(SHEET, head);
    b.put(SHEET, 3, ['전출', 20102, '김파상', null, '대진고', '상문고', 46085, null, '거주지 이전', null, '남하상', '줄 밖 메모']);
    withSerial(b, [3]);
    const s = mk(b);
    await s.load();
    await s.update(s.book!.rows[0], undefined);
    const r = b.sheets[SHEET][2];
    expect(r.slice(1, 12).every((v) => v === '' || v === null || v === undefined)).toBe(true);
    expect(r[12]).toBe('줄 밖 메모');
    expect(r[13]).toBe(1);
    expect(b.formulas[`${SHEET}!3:13`]).toBe('=ROW()-2');
  });

  it('C5 머리글이 적힌 모르는 열(비고)의 값은 여전히 빈 줄이 아니라고 본다', async () => {
    const b = new FakeBook(SHEET, [...HEAD, '비고']);
    b.put(SHEET, 3, [null, null, null, null, null, null, null, null, null, null, null, '비고만']);
    const s = mk(b);
    await s.load();
    expect(await s.add(ent({ name: '새학생' }))).toBe(4);
  });
});

describe('[2회차] 학적변동 담당자: 교사 명단을 못 읽었을 때(I3)', () => {
  const me = { id: 'u', displayName: '박교무', mail: 'park@x.kr', userPrincipalName: 'park@x.kr' };
  const nameOnly = { enrollment: { managers: [{ name: '박교무' }] } };
  it('I3 교사 명단을 읽는 중·실패(teachers 없음)면 이름만 등록된 담당자는 통과시키지 않고 확인 못 함으로 본다', () => {
    const d = { me, settings: nameOnly, homerooms: [] };
    expect(isEnrollManager(DEFAULT_CONFIG, d as never, '박교무')).toBe(false);
    expect(enrollManagerUnchecked(DEFAULT_CONFIG, d as never, '박교무')).toBe(true);
    // 명단을 읽으면 그때 판정(명단에 한 분 → 이메일 비교)
    const ok = { ...d, teachers: [{ name: '박교무', email: 'park@x.kr' }] };
    expect(isEnrollManager(DEFAULT_CONFIG, ok as never, '박교무')).toBe(true);
    expect(enrollManagerUnchecked(DEFAULT_CONFIG, ok as never, '박교무')).toBe(false);
    // 동명이인 둘이면 읽은 뒤에도 통과 안 됨(읽기 실패 한 번으로 다시 열리지 않음)
    const two = { ...d, teachers: [{ name: '박교무', email: 'park@x.kr' }, { name: '박교무(과학)', email: 'park2@x.kr' }] };
    expect(isEnrollManager(DEFAULT_CONFIG, two as never, '박교무')).toBe(false);
  });

  it('I3 이메일로 등록된 담당자는 교사 명단을 못 읽어도 그대로 통과, 안내 대상도 아니다', () => {
    const d = { me, settings: { enrollment: { managers: [{ name: '박교무', email: 'PARK@x.kr' }] } }, homerooms: [] };
    expect(isEnrollManager(DEFAULT_CONFIG, d as never, '박교무')).toBe(true);
    expect(enrollManagerUnchecked(DEFAULT_CONFIG, d as never, '박교무')).toBe(false);
    // 담당자 목록에 내 이름이 없으면 안내하지 않는다
    expect(enrollManagerUnchecked(DEFAULT_CONFIG, { me, settings: { enrollment: { managers: [{ name: '김다른' }] } } } as never, '박교무')).toBe(false);
  });
});

describe('1.62.0 학적변동 생년월일·세부사유 공개 범위', () => {
  const row: IEnrollEntry = { kind: '전출', id: '10101', name: '김가람', birth: '2010-03-04', from: '대진고', to: '다른고', outDate: '2026-12-01', inDate: '', reason: '가정 사정', neis: '', teacher: '김담임' };
  it('옛 설정(privacy 없음)·이상한 값은 모두 보임(예전 동작 유지)', () => {
    expect(enrollPrivacy(undefined)).toEqual({ birth: 'all', reason: 'all' });
    expect(enrollPrivacy({ enrollment: { managers: [] } })).toEqual({ birth: 'all', reason: 'all' });
    expect(enrollPrivacy({ enrollment: { privacy: { birth: 'x' as never } } })).toEqual({ birth: 'all', reason: 'all' });
    expect(enrollHiddenFields({}, false)).toEqual([]);
  });
  it('따로 고르기: 생년월일만 담당자만이면 일반 선생님은 생년월일만 숨김, 담당자·관리자는 그대로', () => {
    const st = { enrollment: { privacy: { birth: 'managers' as const, reason: 'all' as const } } };
    expect(enrollHiddenFields(st, false)).toEqual(['birth']);
    expect(enrollHiddenFields(st, true)).toEqual([]);
    const both = { enrollment: { privacy: { birth: 'managers' as const, reason: 'managers' as const } } };
    expect(enrollHiddenFields(both, false)).toEqual(['birth', 'reason']);
  });
  it('숨긴 칸은 비운 사본을 만들고 원래 줄은 그대로', () => {
    const m = maskEnrollRow(row, ['birth', 'reason']);
    expect(m.birth).toBe('');
    expect(m.reason).toBe('');
    expect(m.name).toBe('김가람');
    expect(row.birth).toBe('2010-03-04');
    expect(maskEnrollRow(row, [])).toBe(row);
  });
  it('채널·1:1 알림에는 생년월일·세부사유가 들어가지 않는다', () => {
    const h1 = channelHtml({ head: '학적변동', entries: [row], appName: '앱' });
    const h2 = enrollChatHtml({ name: '김담임', items: [{ entry: row, why: '담임' }] }, { appName: '앱', byName: '나' });
    [h1, h2].forEach((h) => {
      expect(h).not.toContain('2010');
      expect(h).not.toContain('가정 사정');
    });
  });
  it('저장은 mergeChanged: 그사이 다른 분이 바꾼 채널은 남고 공개 범위만 바뀐다', () => {
    const start = { enrollment: { managers: [{ name: '박' }] } };
    const latest = { enrollment: { managers: [{ name: '박' }], channel: { teamId: 't', channelId: 'c', teamName: 'T', channelName: 'C' } } };
    const mine = { enrollment: { ...start.enrollment, privacy: { birth: 'managers' as const, reason: 'all' as const } } };
    const out = mergeChanged(mine as never, start as never, latest as never) as typeof latest & typeof mine;
    expect(out.enrollment.channel).toBeDefined();
    expect(out.enrollment.privacy).toEqual({ birth: 'managers', reason: 'all' });
  });
});

describe('1.62 검토 1회차 학적변동 공개 범위(I3·D)', () => {
  it('일반 선생님(hide)이면 읽을 때부터 생년월일·세부사유를 비워 저장소 book에도 남지 않는다', async () => {
    const b = new FakeBook();
    const w = mk(b);
    await w.load();
    await w.add(ent({ birth: '2010-05-06', reason: '이사' }));
    const viewer = mk(b);
    viewer.hide = ['birth', 'reason'];
    const got = await viewer.load();
    const r = got.rows.find((x) => x.id === '10307')!;
    expect(r.birth).toBe('');
    expect(r.reason).toBe('');
    expect(r.name).toBe('신입생');
    expect(JSON.stringify(viewer.book)).not.toContain('이사');
    // 담당자(hide 없음)는 그대로
    const mgr = mk(b);
    const r2 = (await mgr.load()).rows.find((x) => x.id === '10307')!;
    expect(r2.reason).toBe('이사');
    expect(r2.birth).toBe('2010-05-06');
  });
  it('redactRows: 숨길 칸이 없으면 같은 배열, 있으면 비운 사본', () => {
    const rows = [{ ...ent({ reason: '가정 사정' }), row: 3 }];
    expect(redactRows(rows, [])).toBe(rows);
    expect(redactRows(rows, ['reason'])[0].reason).toBe('');
    expect(rows[0].reason).toBe('가정 사정');
  });
  it('일반 선생님 화면 한 줄 안내', () => {
    expect(hiddenFieldsNote(['birth', 'reason'])).toBe('생년월일·세부사유는 담당자만 볼 수 있게 설정되어 있습니다.');
    expect(hiddenFieldsNote(['birth'])).toBe('생년월일은 담당자만 볼 수 있게 설정되어 있습니다.');
    expect(hiddenFieldsNote(['reason'])).toBe('세부사유는 담당자만 볼 수 있게 설정되어 있습니다.');
    expect(hiddenFieldsNote([])).toBe('');
  });
  it('같은 저장소에서 공개 범위가 바뀌어 다시 읽으면 그때부터 비우고, 풀리면 다시 보인다', async () => {
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    await s.add(ent({ birth: '2010-05-06', reason: '이사' }));
    expect((await s.load()).rows.find((x) => x.id === '10307')!.reason).toBe('이사');
    s.hide = ['reason'];
    const hidden = (await s.load()).rows.find((x) => x.id === '10307')!;
    expect(hidden.reason).toBe('');
    expect(hidden.birth).toBe('2010-05-06');
    s.hide = [];
    expect((await s.load()).rows.find((x) => x.id === '10307')!.reason).toBe('이사');
  });
});

describe('[1.62 2회차] 학적 표 모바일 폭(D6)', () => {
  const dir = path.join(__dirname, '../../../../src/webparts/reportSorter/components');
  const view = fs.readFileSync(path.join(dir, 'EnrollmentView.tsx'), 'utf8');
  const scss = fs.readFileSync(path.join(dir, 'ReportSorter.module.scss'), 'utf8');
  it('전·현 학교 칸은 최소 폭, 날짜 칸은 한 줄', () => {
    expect(view).toContain('<td className={styles.enrSchool}>{r.from}</td>');
    expect(view).toContain('<td className={styles.enrSchool}>{r.to}</td>');
    expect(view).toContain('<td className={styles.enrDate}>{dotDate(r.outDate)}</td>');
    expect(view).toContain('<td className={styles.enrDate}>{dotDate(r.inDate)}</td>');
    expect(scss).toMatch(/\.enrSchool \{ min-width: 6\.5em;/);
    expect(scss).toMatch(/\.enrDate \{ white-space: nowrap; \}/);
  });
});

describe('1.70.0 우리 반 자동 반영: 올해 학년도 시트만 읽기(사용자: 2027학년도에 옛 시트를 반영하면 안 됨)', () => {
  const row = (name: string, id: string): Cell[] => ['전출', id, name, '2009.01.01.', '', '', 46000, '', '', '', ''];
  it('이름 고르기: 정확한 이름 우선, 띄어쓰기 달라도 찾음, 다른 학년도는 안 고름', () => {
    expect(yearEnrollSheet(['2026학년도 학적변동', '2027학년도 학적변동'], 2027)).toBe('2027학년도 학적변동');
    expect(yearEnrollSheet(['2026학년도 학적변동', '학적변동 현황'], 2027)).toBeUndefined();
    expect(yearEnrollSheet(['2027 학년도 학적 변동'], 2027)).toBe('2027 학년도 학적 변동');
    expect(yearEnrollSheet(['2027학년도 학적변동(사본)', '2027학년도 학적변동'], 2027)).toBe('2027학년도 학적변동');
    expect(yearEnrollSheet(['12027학년도 학적변동'], 2027)).toBeUndefined();
    expect(yearEnrollSheet([], 2027)).toBeUndefined();
  });
  it('2027학년도인데 2026 시트만 있으면 읽지 않고 NoYearSheetError', async () => {
    const b = new FakeBook('2026학년도 학적변동');
    b.put('2026학년도 학적변동', 3, row('작년학생', '20101'));
    const e = await mk(b).load(undefined, { year: 2027 }).then(() => undefined, (x) => x);
    expect(isNoYearSheet(e)).toBe(true);
    expect(isNoYearSheet(new Error('x'))).toBe(false);
    expect(b.log.filter((x) => x === 'used').length).toBe(1); // 현황 시트만 읽고 옛 입력 시트는 안 읽음
  });
  it('현황 시트 조회 칸이 옛 시트를 가리켜도 올해 시트를 읽음', async () => {
    const b = new FakeBook('2026학년도 학적변동');
    b.put('2026학년도 학적변동', 3, row('작년학생', '20101'));
    const g: Cell[][] = [];
    g[0] = ['■ 학생 전출입 입력'];
    g[1] = [null, ...HEAD];
    b.sheets['2027학년도 학적변동'] = g;
    b.put('2027학년도 학적변동', 3, row('올해학생', '20102'));
    const book = await mk(b).load(undefined, { year: 2027 });
    expect(book.sheet).toBe('2027학년도 학적변동');
    expect(book.rows.map((r) => r.name)).toEqual(['올해학생']);
  });
  it('year 없이 부르면 예전처럼(학적변동 기능 화면은 그대로)', async () => {
    const b = new FakeBook('2026학년도 학적변동');
    const g: Cell[][] = [];
    g[0] = [];
    g[1] = [null, ...HEAD];
    b.sheets['2027학년도 학적변동'] = g;
    const book = await mk(b).load();
    expect(book.sheet).toBe('2026학년도 학적변동');
  });
  it('우리 반 화면은 올해 학년도로 부르고 없으면 안내만', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/MyClassView.tsx'), 'utf8');
    expect(src).toMatch(/\.load\(undefined, \{ year \}\)/);
    expect(src).toMatch(/setEnrollState\('noYear'\)/);
    expect(src).toMatch(/시트가 아직 없어 전입·전출을 반영하지 않습니다/);
  });
});

// ---------------------------------------------------------------- 3회차 g6: E-34 다시 입력, E-35~E-39

describe('3회차 E-34 다시 확인에서 기록되지 않았으면 적었던 내용을 다시 채운다', () => {
  const blank = ent({ kind: '전입', id: '', name: '', birth: '', from: '', to: '대진고', outDate: '', inDate: '2026-12-14', reason: '', neis: '', teacher: '' });
  it('빈 입력 칸이면 쓴 내용, 같은 학생을 적는 중이면 지금 칸을 살려 합침, 다른 학생이면 덮지 않음', () => {
    const wrote = ent({ id: '10307', name: '신입생', reason: '이사' });
    expect(refillAfterRecheck(blank, wrote, blank)).toEqual(wrote);
    expect(refillAfterRecheck({ ...blank, kind: '전출', inDate: '2026-12-01' }, wrote, blank)).toEqual(wrote);
    expect(refillAfterRecheck({ ...wrote, reason: '고친 사유' }, wrote, blank)!.reason).toBe('고친 사유');
    expect(refillAfterRecheck({ ...blank, id: '20101', name: '다른학생' }, wrote, blank)).toBeUndefined();
    expect(refillAfterRecheck(blank, undefined, blank)).toBeUndefined();
  });
  it('쓴 뒤 확인 읽기가 실패해도 쓰지 못했다고 하지 않고, 같은 학생을 두 줄로 쓰지 않는다(R10B-1)', async () => {
    const b = new FakeBook();
    const s = mk(b);
    s.readbackWait = 1;
    await s.load();
    const x = s as unknown as { readRow: (row: number) => Promise<unknown> };
    const real = x.readRow.bind(s);
    let n = 0;
    x.readRow = (row) => (n++ ? real(row) : Promise.reject(Object.assign(new Error('서버 오류'), { status: 500 })));
    const row = await s.add(ent({ id: '10431', name: '테스트4' }));
    expect(n).toBeGreaterThan(1);
    expect(s.isUnverified(row)).toBe(false);
    expect(s.book!.rows.filter((r) => r.id === '10431')).toHaveLength(1);
  });
  it('확인 못 한 줄의 내용을 꺼낼 수 있고, 다시 확인에서 빈 줄이면 그 줄을 다시 쓸 수 있다', async () => {
    const b = new FakeBook();
    b.staleWithoutSession = true;
    b.noSession = true;
    const s = mk(b);
    s.readbackWait = 1;
    await s.load();
    const row = await s.add(ent({ id: '10430', name: '테스트3' }));
    expect(s.isUnverified(row)).toBe(true);
    const wrote = s.unverifiedEntry(row)!;
    expect(wrote.id).toBe('10430');
    // 꺼낸 것은 사본(고쳐도 저장소 쪽은 그대로)
    wrote.name = '바뀜';
    expect(s.unverifiedEntry(row)!.name).toBe('테스트3');
    // 엑셀에서 그 줄이 사라졌다(다른 분이 지움)
    b.put(SHEET, row, []);
    b.staleWithoutSession = false;
    expect(await s.recheck(row)).toBe('empty');
    expect(s.unverifiedEntry(row)).toBeUndefined();
    expect(s.book!.rows.some((r) => r.row === row)).toBe(false);
  });
});

describe('3회차 E-35·E-36·E-37 엑셀 세션·끝 행·시트 이름', () => {
  it('E-35 세션을 못 열면 세션 없이 쓰되 한 줄 알린다', async () => {
    const b = new FakeBook();
    b.noSession = true;
    const s = mk(b);
    await s.load();
    await s.add(ent({}));
    expect(s.takeWarnings().join()).toMatch(/세션을 열지 못해/);
  });
  it('E-35 세션이 열리면 알림 없음', async () => {
    const b = new FakeBook();
    const s = mk(b);
    await s.load();
    await s.add(ent({}));
    expect(s.takeWarnings().join()).not.toMatch(/세션을 열지 못해/);
  });
  it('E-36 298건을 넘게 써 있어도 그 뒤 줄에 이어 쓴다', async () => {
    const b = new FakeBook();
    for (let r = 3; r <= 302; r++) b.put(SHEET, r, ['전입', 10000 + r, `학생${r}`, null, null, '대진고', null, 46084, null, null, null]);
    const s = mk(b);
    const book = await s.load();
    expect(book.lastRow).toBeGreaterThan(302);
    expect(await s.add(ent({ id: '20301', name: '늦은전입' }))).toBe(303);
  });
  it("E-37 이름에 작은따옴표가 있는 시트도 찾는다", async () => {
    const name = "2026학년도 학적변동(교무's)";
    const b = new FakeBook(name);
    const s = mk(b);
    const book = await s.load(name);
    expect(book.sheet).toBe(name);
    await s.add(ent({}));
    expect(b.rowVals(name, 3)[2]).toBe('신입생');
  });
});

describe('3회차 E-38·E-39 팀·채널 목록, 채널 글 400', () => {
  type Pages = { [path: string]: { value: { id: string; displayName: string }[]; next?: string } };
  const pager = (pages: Pages): { seen: string[]; call: <T>(m: string, p: string) => Promise<T> } => ({
    seen: [] as string[],
    call<T>(m: string, p: string): Promise<T> {
      this.seen.push(p);
      const pg = pages[p];
      if (!pg) return Promise.reject(new GraphError(404, 'nf'));
      return Promise.resolve({ value: pg.value, ...(pg.next ? { '@odata.nextLink': pg.next } : {}) } as unknown as T);
    }
  });
  it('E-38 다음 쪽까지 모두 읽는다', async () => {
    const g = pager({
      '/me/joinedTeams?$select=id,displayName': { value: [{ id: 't2', displayName: '나팀' }], next: 'https://graph.microsoft.com/v1.0/me/joinedTeams?$skiptoken=2' },
      'https://graph.microsoft.com/v1.0/me/joinedTeams?$skiptoken=2': { value: [{ id: 't1', displayName: '가팀' }] },
      '/teams/t1/channels?$select=id,displayName': { value: [{ id: 'c1', displayName: '일반' }], next: 'p2' },
      p2: { value: [{ id: 'c2', displayName: '공지' }] }
    });
    expect((await listMyTeams(g as never)).map((t) => t.id)).toEqual(['t1', 't2']);
    expect((await listChannels(g as never, 't1')).map((t) => t.id)).toEqual(['c1', 'c2']);
  });
  it('E-39 권한·채널 문제 400은 서식을 바꿔 다시 올리지 않는다', async () => {
    expect(bannerRejected(new GraphError(400, 'Invalid attachment content'))).toBe(true);
    expect(bannerRejected(new GraphError(400, 'Forbidden: user does not have permission'))).toBe(false);
    expect(bannerRejected(new GraphError(400, 'Channel not found', 'NotFound'))).toBe(false);
    expect(bannerRejected(new GraphError(403, 'x'))).toBe(false);
    const bodies: unknown[] = [];
    const g = {
      call: async (_m: string, _p: string, body: unknown): Promise<unknown> => {
        bodies.push(body);
        throw new GraphError(400, 'Thread is archived', 'BadRequest');
      }
    } as unknown as Graph;
    await expect(postToChannel(g, { teamId: 't', channelId: 'c', teamName: '', channelName: '' }, '<p>x</p>', { title: '알림' })).rejects.toMatchObject({ status: 400 });
    expect(bodies).toHaveLength(1);
    // 서식 때문이면 단순한 형식으로 한 번 더
    const bodies2: unknown[] = [];
    const g2 = {
      call: async (_m: string, _p: string, body: unknown): Promise<unknown> => {
        bodies2.push(body);
        if (bodies2.length === 1) throw new GraphError(400, 'Invalid attachment content');
        return {};
      }
    } as unknown as Graph;
    expect(await postToChannel(g2, { teamId: 't', channelId: 'c', teamName: '', channelName: '' }, '<p>x</p>', { title: '알림' })).toBe('plain');
    expect(bodies2).toHaveLength(2);
  });
});
