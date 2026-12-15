/**
 * 7회차 g2 고침 시험(가짜 이름·가짜 SharePoint·가짜 Graph만 씀. 실제 학교 시스템에는 보내지 않는다)
 *  - R6C-1·R6F-3 학생 정보 파일: 기록 줄이 없을 때 '손 공유'로 보는 것은 처음 맞출 때(기록 파일 없음·표시 없음)만.
 *    믿지 못한 기록에 줄이 없으면 보류, 믿는 기록(표시 있음)에 줄이 없으면 앞 버전처럼 앱이 넣은 분으로 봄.
 *    처음 맞춤으로 둔 분은 정상이 아니게 반별로 보이고, 기록 저장 실패도 알림
 *  - R6U-9 남은 사람 메일이 '공유 링크·그룹' 목록처럼 읽히지 않게
 *  - R6U-7 겹친 알림 안내·예약 수
 *  - R6U-6 시험 감독 채널 권한 멈춤 안내
 *  - R6U-5 채널 권한 글(Entra 앱 이름을 단정하지 않음)
 *  - R6U-8 간편 관리센터 실행기 오류(관리자에게 부탁)
 */
import * as fs from 'fs';
import * as path from 'path';
import * as store from './store';
import { ICenterFolderDeps } from './centerFolder';
import { IClassLockResult, IGrantMap, IGrantRead, IGrantSaveOpts, IGrantStore, classLockNote, grantStore, lockAllClassFiles, lockClassFiles } from './classFileLock';
import { DutyReminders, IRemindFields, dedupedNote, remindTitle } from './dutyRemind';
import { examChannelStopText } from './examSend';
import { armErrorText } from './graphRunner';
import { DETAIL_SPLIT, splitDetail } from './errorDetail';
import { Graph } from './graph';
import { IAppConfig } from './config';

const ROOT = path.join(__dirname, '../../../..');
const src = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');
const status = (s: number): Error => Object.assign(new Error(`e${s}`), { status: s });
const LOC = { driveId: 'D', path: 'S', folderId: 'F' };

interface IRow {
  PrincipalId: number;
  Member?: { Email?: string; PrincipalType?: number; LoginName?: string };
}
const person = (id: number, email: string): IRow => ({ PrincipalId: id, Member: { Email: email, PrincipalType: 1 } });

/**
 * 학년도마다 반 파일이 든 가짜 SharePoint. years[학년도] = [파일 이름, 항목 번호, 지금 권한]. 모든 파일은 이미 잠겨 있음
 */
function fakeSp(years: { [y: number]: [string, string, IRow[]][] }, ensure: { [m: string]: number }): { d: ICenterFolderDeps; log: string[] } {
  const log: string[] = [];
  const roles: { [item: string]: IRow[] } = {};
  Object.keys(years).forEach((y) => years[Number(y)].forEach((f) => (roles[f[1]] = f[2])));
  const d: ICenterFolderDeps = {
    call: async <T>(_m: string, p: string): Promise<T> => {
      const dec = decodeURIComponent(p);
      const yd = /우리 반\/(\d{4})학년도\/학생 정보\?\$select=id$/.exec(dec);
      if (yd) {
        if (!years[Number(yd[1])]) throw status(404);
        return { id: `DIR${yd[1]}` } as unknown as T;
      }
      if (/:\/우리 반\?\$select=id$/.test(dec)) return { id: 'ROOT' } as unknown as T;
      if (dec.indexOf('/items/ROOT/children') >= 0) return { value: Object.keys(years).map((y) => ({ name: `${y}학년도`, folder: {} })) } as unknown as T;
      const ch = /\/items\/DIR(\d{4})\/children/.exec(dec);
      if (ch)
        return {
          value: years[Number(ch[1])].map((f) => ({ id: f[1], name: f[0], file: {}, sharepointIds: { siteUrl: 'https://s', listId: 'L', listItemId: f[1] } }))
        } as unknown as T;
      throw status(404);
    },
    sp: async <T>(_u: string, m: string, p: string, body?: unknown): Promise<T> => {
      if (m !== 'GET') {
        if (p === 'web/ensureuser') {
          const mail = String((body as { logonName: string }).logonName).split('|').pop()!;
          return { Id: ensure[mail] || 99 } as unknown as T;
        }
        log.push(`${m} ${p}`);
        return undefined as unknown as T;
      }
      if (p.indexOf('associatedownergroup') >= 0) return { Id: 1 } as unknown as T;
      if (p.indexOf('associatedmembergroup') >= 0) return { Id: 21 } as unknown as T;
      if (p.indexOf('associatedvisitorgroup') >= 0) return { Id: 22 } as unknown as T;
      if (p.indexOf('site?$select=GroupId') === 0) return { GroupId: '' } as unknown as T;
      if (p.indexOf('getbytype') >= 0) return { Id: 30 } as unknown as T;
      if (p.indexOf('HasUniqueRoleAssignments') >= 0) return { HasUniqueRoleAssignments: true } as unknown as T;
      const it = /items\((\d+)\)\/roleassignments\?/.exec(p);
      if (it) return { value: roles[it[1]] || [] } as unknown as T;
      return {} as unknown as T;
    }
  };
  return { d, log };
}
const deletes = (log: string[]): number[] =>
  log
    .filter((x) => x.indexOf('DELETE') === 0)
    .map((x) => Number(/getbyprincipalid\((\d+)\)/.exec(x)![1]))
    .sort((a, b) => a - b);

/** 가짜 기록 저장소: read가 돌려줄 값, 저장한 것(opts 포함), 저장 실패 */
const fakeMarks = (r: IGrantRead, fail?: boolean): { marks: IGrantStore; saved: { c: IGrantMap; o?: IGrantSaveOpts }[]; reads: () => number } => {
  const saved: { c: IGrantMap; o?: IGrantSaveOpts }[] = [];
  let n = 0;
  return {
    saved,
    reads: () => n,
    marks: {
      load: async () => r.items,
      read: async () => {
        n++;
        return r;
      },
      save: async (c, o) => {
        if (fail) throw status(403);
        saved.push({ c, ...(o ? { o } : {}) });
      }
    }
  };
};

// 반 파일 1-1: 관리자 7, 담임(지금) 8, 옛 담임 9(앱이 넣었던 분), 부담임 10(손으로 공유)
const file11 = (): IRow[] => [{ PrincipalId: 1 }, person(7, 'boss@x'), person(8, 'ga@x'), person(9, 'old-homeroom@x'), person(10, 'co-teacher@x')];
const ENS = { 'boss@x': 7, 'ga@x': 8, 'na@x': 11 };

describe('R6C-1 학생 정보 파일: 기록 줄이 없을 때', () => {
  it('믿지 못한 기록에서 반 파일 줄이 지워졌으면 그 파일은 보류: 아무도 빼지 않고, 남은 분을 앱이 넣었을 수 있는 분으로 알리며 정상이 아님', async () => {
    const f = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    // 고친 분을 믿지 못한 기록: 다른 파일(l|2)만 남아 있고 이 반 파일(l|1) 줄은 지워짐
    const m = fakeMarks({ items: {}, hold: ['l|2'], suspect: { 'l|2': [5] }, untrusted: true });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([]);
    expect(r).toMatchObject({ ok: true, held: ['old-homeroom@x', 'co-teacher@x'], heldFiles: 1 });
    expect(r.firstKept).toBeUndefined();
    // 새 기록에 이어 가서 다음에 맞출 때 지금 담임·관리자가 아니면 빠짐
    expect(m.saved[0].c).toEqual({ 'l|1': [7, 8, 9, 10] });
    const note = classLockNote(r)!;
    expect(note.ok).toBe(false);
    expect(note.text).toContain('old-homeroom@x');
    expect(note.text).toContain('한 번 더 열면');
    expect(note.detail).toBe('1-1 (보류): old-homeroom@x, co-teacher@x');
    // 다음 회차(믿는 기록, 표시 있음): 옛 담임·보류된 분은 빠짐
    const f2 = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const m2 = fakeMarks({ items: m.saved[0].c, classes: true });
    await lockClassFiles(f2.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m2.marks);
    expect(deletes(f2.log)).toEqual([9, 10]);
  });

  it('기록 파일이 없음(처음 맞춤·지워짐): 손 공유로 보아 빼지 않되 정상이 아니고, 반별로 남은 분을 모두 보이며 표시를 남김', async () => {
    const f = fakeSp(
      {
        2026: [
          ['학생 상세 1-1.xlsx', '1', file11()],
          ['학생 상세 1-2.xlsx', '2', [{ PrincipalId: 1 }, person(7, 'boss@x'), person(11, 'na@x'), person(12, 'counsel@x')]]
        ]
      },
      ENS
    );
    const m = fakeMarks({ items: {}, absent: true });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], (_g, c) => [c === 1 ? 'ga@x' : 'na@x'], m.marks);
    expect(deletes(f.log)).toEqual([]);
    expect(r).toMatchObject({ ok: true, firstKept: true, keptPeople: ['old-homeroom@x', 'co-teacher@x', 'counsel@x'] });
    expect(r.keptBy).toEqual({ '1-1': ['old-homeroom@x', 'co-teacher@x'], '1-2': ['counsel@x'] });
    // 학생 정보 파일을 이 기록으로 맞췄다는 표시(다음부터는 줄 없는 반 파일을 손 공유로 보지 않음)
    // 학생 정보 파일을 이 학년도는 처음 맞춤으로 다 맞췄다는 표시(한 학년도만 보는 lockClassFiles는 '모두 맞춤'을 남기지 않음, R8C-1)
    expect(m.saved).toEqual([{ c: { 'l|1': [7, 8], 'l|2': [7, 11] }, o: { classYears: [2026] } }]);
    const note = classLockNote(r)!;
    expect(note.ok).toBe(false);
    expect(note.text).toContain('파일 권한 기록이 없어(처음 맞춤이거나 기록 파일이 지워짐)');
    expect(r.firstAbsent).toBe(true);
    expect(note.text).toContain('반별로 남은 분');
    expect(note.detail).toBe('1-1: old-homeroom@x, co-teacher@x\n1-2: counsel@x');
  });

  it('믿는 기록에 표시가 없음(연수증 줄만 있음): 처음 맞춤으로 봄', async () => {
    const f = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const m = fakeMarks({ items: { 'l|99': [7] } });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([]);
    expect(r.firstKept).toBe(true);
    expect(m.saved[0].o).toEqual({ classYears: [2026] });
    // 기록 파일은 있으므로 '기록 파일이 지워짐'이라 하지 않음(R8U-4)
    expect(r.firstAbsent).toBeUndefined();
    const note = classLockNote(r)!;
    expect(note.text).toContain('이 앱 버전에서 처음 맞춰');
    expect(note.text).not.toContain('지워짐');
  });

  it('믿는 기록(표시 있음)에 줄이 없는 반 파일: 앞 버전처럼 사람은 앱이 넣은 분으로 보아 지금 담임·관리자가 아니면 뺌', async () => {
    const f = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const m = fakeMarks({ items: { 'l|2': [7] }, classes: true });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([9, 10]);
    expect(r.firstKept).toBeUndefined();
    expect(r.keptPeople).toBeUndefined();
    // 이미 표시가 있으니 다시 표시를 쓰지 않음
    expect(m.saved).toEqual([{ c: { 'l|1': [7, 8] } }]);
  });

  it('기록 줄이 있는 파일은 표시와 관계없이 기록대로(손 공유는 남고 옛 담임만 빠짐)', async () => {
    const f = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const m = fakeMarks({ items: { 'l|1': [7, 9] }, classes: true });
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([9]);
    expect(r.keptBy).toEqual({ '1-1': ['co-teacher@x'] });
    const note = classLockNote(r)!;
    expect(note.ok).toBe(true);
    expect(note.text).toContain('담임이 바뀐 반에서 예전 담임이 보이면');
  });

  it('기록을 저장하지 못하면 결과가 정상이 아니고 화면에 알림', async () => {
    const f = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const m = fakeMarks({ items: { 'l|1': [7, 9] }, classes: true }, true);
    const r = await lockClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(r).toMatchObject({ ok: false, saveFailed: true });
    const note = classLockNote(r)!;
    expect(note.ok).toBe(false);
    expect(note.text).toContain('파일 권한 기록');
    expect(note.text).toContain('저장하지 못했습니다');
    // lockAllClassFiles도 같음
    const f2 = fakeSp({ 2026: [['학생 상세 1-1.xlsx', '1', file11()]] }, ENS);
    const all = await lockAllClassFiles(f2.d, LOC, 2026, ['boss@x'], () => ['ga@x'], fakeMarks({ items: {}, absent: true }, true).marks);
    expect(all).toMatchObject({ ok: false, saveFailed: true, firstKept: true });
  });

  it('여러 학년도를 맞춰도 기록은 한 번 읽고 한 번 쓴다(두 번째 학년도도 처음 맞춤으로 봄), 지난 학년도 파일은 학년도를 붙여 보임', async () => {
    const f = fakeSp(
      {
        2025: [['학생 상세 2-1.xlsx', '5', [{ PrincipalId: 1 }, person(7, 'boss@x'), person(13, 'last-year@x')]]],
        2026: [['학생 상세 1-1.xlsx', '1', file11()]]
      },
      ENS
    );
    const m = fakeMarks({ items: {}, absent: true });
    const r = await lockAllClassFiles(f.d, LOC, 2026, ['boss@x'], () => ['ga@x'], m.marks);
    expect(deletes(f.log)).toEqual([]);
    expect(m.reads()).toBe(1);
    expect(m.saved.length).toBe(1);
    expect(m.saved[0]).toEqual({ c: { 'l|5': [7], 'l|1': [7, 8] }, o: { classes: true } });
    expect(r.keptBy).toEqual({ '2025학년도 2-1': ['last-year@x'], '1-1': ['old-homeroom@x', 'co-teacher@x'] });
    expect(classLockNote(r)!.detail).toBe('1-1: old-homeroom@x, co-teacher@x\n2025학년도 2-1: last-year@x');
  });
});

describe('R6C-1 grantStore: 기록 파일 없음·믿지 못함·표시', () => {
  /** 기록 파일 하나(쓴 분·내용). body가 undefined면 404 */
  const graphOf = (by: string, body: unknown): Pick<Graph, 'call'> => ({
    call: (async (_m: string, p: string) => {
      if (body === undefined) throw status(404);
      if (p.indexOf('$select=id,lastModifiedBy') >= 0) return { id: 'G', lastModifiedBy: { user: { email: by } } };
      if (p.indexOf('/content') >= 0) return body;
      throw status(404);
    }) as unknown as Graph['call']
  });
  afterEach(() => jest.restoreAllMocks());

  it('읽기: 404는 absent, 믿지 못한 기록은 untrusted, 믿는 기록의 표시는 classes', async () => {
    expect(await grantStore(graphOf('boss@x', undefined), LOC, ['boss@x']).read!()).toEqual({ items: {}, absent: true });
    expect(await grantStore(graphOf('teacher@x', { v: 1, items: { 'l|1': [7] }, classes: true }), LOC, ['boss@x']).read!()).toEqual({
      items: {},
      hold: ['l|1'],
      suspect: { 'l|1': [7] },
      untrusted: true
    });
    expect(await grantStore(graphOf('boss@x', { v: 1, items: { 'l|1': [7] }, classes: true }), LOC, ['boss@x']).read!()).toEqual({ items: { 'l|1': [7] }, classes: true });
  });

  it('쓰기: 바뀐 것이 없어도 표시는 남기고, 있던 표시는 이어 씀', async () => {
    let written: unknown;
    const calls: number[] = [];
    jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
      calls.push(1);
      written = (mutate as (c: unknown) => unknown)({ v: 1, items: { 'l|9': [3] } });
      return written as never;
    });
    const st = grantStore(graphOf('boss@x', { v: 1, items: { 'l|9': [3] } }), LOC, ['boss@x']);
    await st.read!();
    await st.save({});
    expect(calls.length).toBe(0);
    await st.save({}, { classes: true });
    expect(written).toEqual({ v: 1, items: { 'l|9': [3] }, classes: true });
    jest.spyOn(store, 'updateJson').mockImplementation(async (_g, _l, _r, mutate) => {
      written = (mutate as (c: unknown) => unknown)({ v: 1, items: { 'l|9': [3] }, classes: true });
      return written as never;
    });
    await st.save({ 'l|1': [7] });
    expect(written).toEqual({ v: 1, items: { 'l|9': [3], 'l|1': [7] }, classes: true });
  });
});

describe('R6U-9 남은 사람과 공유 링크·그룹을 나눠 적음', () => {
  const base: IClassLockResult = { ok: true, locked: 0, fixed: 1, same: 0, skipped: [], unknown: [] };
  it('그룹·링크와 사람이 함께', () => {
    const t = classLockNote({ ...base, foreign: 2, foreignGroups: 1, keptPeople: ['a@x', 'b@x'] })!.text;
    expect(t).toContain('앱이 넣지 않은 공유 링크·그룹이 있고, 앱이 넣지 않은 사람 2명(a@x, b@x)도 있어 그대로 두었습니다');
    expect(t).not.toContain('공유 링크·그룹·사람(');
  });
  it('사람만', () => {
    const t = classLockNote({ ...base, foreign: 1, keptPeople: ['a@x'] })!.text;
    expect(t).toContain('앱이 넣지 않은 사람 1명(a@x)이 있어 그대로 두었습니다');
    expect(t).not.toContain('공유 링크');
  });
  it('그룹·링크만', () => {
    const t = classLockNote({ ...base, foreign: 1, foreignGroups: 1 })!.text;
    expect(t).toContain('앱이 넣지 않은 공유 링크·그룹이 있어 그대로 두었습니다');
  });
});

describe('R6U-7 겹친 알림: 이 기기가 이번에 건 알림만 지운다는 글, 예약 수에서 뺌', () => {
  const TODAY = '2026-12-15';
  const D = '2026-12-21';
  const fields = (cc: boolean, to: string, notifyDate: string): IRemindFields => ({
    Title: remindTitle({ cc, kind: 'lunch', date: D, before: 1, rest: cc ? to : '지도 1' }),
    NotifyDate: notifyDate,
    ToEmail: to,
    Message: 'm',
    Sent: false,
    Sender: '담당'
  });
  it('dedupedNote', () => {
    const t = dedupedNote(2);
    expect(t).toContain('다른 기기에서 이미 건 같은 알림과 겹친 이번 알림 2건은 지웠습니다');
    expect(t).not.toContain('하나만 남겼습니다');
    expect(src('src/webparts/reportSorter/components/DutyView.tsx')).not.toContain('하나만 남겼습니다');
  });
  it('replace: 지운 담당자 사본 수를 따로 센다', async () => {
    const notify = '2026-12-20';
    const copy = fields(true, 'mgr@x', notify);
    const duty = fields(false, 'a@x', notify);
    // 다른 기기가 먼저 건 같은 알림 둘(더 작은 번호)
    const rows: { [id: string]: IRemindFields } = { '3': { ...copy }, '4': { ...duty } };
    let next = 10;
    const g = {
      call: async (method: string, p: string, body?: { fields: IRemindFields }) => {
        if (method === 'POST') {
          const id = String(next++);
          rows[id] = { ...body!.fields, Sent: false };
          return { id };
        }
        if (method === 'DELETE') {
          delete rows[p.split('/').pop()!];
          return {};
        }
        const d = /NotifyDate eq '([^']+)'/.exec(p)![1];
        return { value: Object.keys(rows).filter((id) => rows[id].NotifyDate === d).map((id) => ({ id, fields: rows[id] })) };
      }
    };
    const r = new DutyReminders(g as unknown as Graph, {} as IAppConfig);
    (r as unknown as { ref: Promise<unknown> }).ref = Promise.resolve({ siteId: 's', listId: 'l', webUrl: '' });
    const res = await r.replace([duty, copy], [], { dedupeFrom: '2026-12-16', dedupeToday: TODAY });
    expect(res).toMatchObject({ added: 2, deduped: 2, dedupedCopies: 1 });
    expect(Object.keys(rows).sort()).toEqual(['3', '4']);
  });
  it('화면 수: 예약 수는 지운 이번 알림을 뺀 수', () => {
    const v = src('src/webparts/reportSorter/components/DutyView.tsx');
    expect(v).toContain('adds.length - (r.deduped || 0) - nC');
    expect(v).toContain('r.dedupedCopies');
    expect(v).toContain('done.added - (done.deduped || 0)');
  });
});

describe('R6U-6 시험 감독: 채널 권한에서 멈추면 개인 채팅만 보내는 길을 알림', () => {
  const why = "권한 확인 창에서 '동의'를 누르지 않아 멈췄습니다. 다른 기능은 그대로 쓸 수 있습니다. 관리자에게 부탁해 주세요.";
  it('개인 채팅도 보내는 중이면', () => {
    const t = examChannelStopText(why, true);
    expect(t).not.toContain('다른 기능은 그대로');
    expect(t).toContain('개인 채팅도 아직 보내거나 예약하지 않았습니다');
    expect(t).toContain("'채널에 감독배정표 올리기'를 '올리지 않기'로 바꾼 뒤 다시 보내 주세요");
    expect(t).toContain('관리자에게 부탁해 주세요.');
  });
  it('개인 채팅을 보내지 않기로 했으면 그 길은 말하지 않음', () => {
    const t = examChannelStopText(why, false);
    expect(t).not.toContain('올리지 않기');
    expect(t).toContain('아직 아무것도 올리지 않았습니다');
  });
  it('화면이 이 글을 씀', () => {
    expect(src('src/webparts/reportSorter/components/ExamView.tsx')).toContain("examChannelStopText(friendlyError(e), personal !== 'none')");
  });
});

describe('R6U-5 채널 권한 글', () => {
  it('두 번 모두 동의하지 않음을 분명히, Entra 앱 이름은 단정하지 않고 클라이언트 ID로 찾게', () => {
    const auth = src('web/auth.ts');
    expect(auth).toContain("권한 확인 창에서 두 번 모두 '동의'를 누르지 않아(또는 창이 닫혀) 채널 기능을 멈췄습니다");
    expect(auth).not.toContain("'동의'를 두 번 누르지 않아");
    expect(auth).not.toContain("'대진고 편의 기능'(웹 버전");
    // 위치 글은 서비스(env.entraAppWhere) 하나로(R8U-6)
    expect(auth).toContain("import { entraAppWhere } from '../src/webparts/reportSorter/services/env'");
    expect(src('src/webparts/reportSorter/services/env.ts')).toContain('인 앱(앱 이름은 학교마다 다릅니다)');
    const id = (JSON.parse(src('web/public/app-config.json')) as { clientId: string }).clientId;
    const yc = src('src/webparts/reportSorter/services/yearChecklist.ts');
    const hd = src('src/webparts/reportSorter/services/handoverDoc.ts');
    const guide = src('src/webparts/reportSorter/components/AdminGuide.tsx');
    [yc, hd].forEach((t) => {
      expect(t).toContain(`클라이언트 ID가 ${id}인 앱`);
      expect(t).not.toContain('모든 애플리케이션 › ‘대진고 편의 기능’');
      expect(t).not.toContain('앱 등록 › 이 앱 ›');
    });
    expect(yc).toContain('두 번 모두 ‘동의’를 누르지 않으면');
    expect(yc).not.toContain('두 번째로 거절하거나');
    expect(guide).not.toContain('&apos;대진고 편의 기능&apos;(위 클라이언트 ID)');
    expect(guide).not.toContain('앱 등록 ›\n            이 앱 ›');
    // 앱이 정한 이름이 아닌 Entra 이름을 다른 오류 글에서도 단정하지 않음
    ['services/academicSync.ts', 'services/meeting.ts'].forEach((f) => expect(src(`src/webparts/reportSorter/${f}`)).not.toContain("앱 등록 › '대진고 편의 기능'"));
  });
});

describe('R6U-8 간편 관리센터 실행기 오류', () => {
  it('영어 원문은 관리자용 자세히로, 관리 화면은 관리자에게 부탁', () => {
    const t = armErrorText(new Error('InternalServerError: Something bad'));
    const p = splitDetail(t);
    expect(p.text).toContain('관리자에게 ⚙️ 관리 › 실행기 자동 작업의 실행기 상태 확인을 부탁해 주세요');
    expect(p.text).not.toContain('Something bad');
    expect(p.detail).toBe('InternalServerError: Something bad');
    expect(t).toContain(DETAIL_SPLIT);
  });
  it('간편 관리센터 결과·기록·안내 막대가 DetailText로 원문을 접음', () => {
    const v = src('src/webparts/reportSorter/components/M365CenterView.tsx');
    expect(v).toContain('<DetailText text={f.error} />');
    expect(v).toContain('<DetailText text={n} />');
    expect(v).toContain('<DetailText text={note.text} />');
    expect(v).toContain('<DetailText text={loadErr} />');
    const c = src('src/webparts/reportSorter/components/M365Create.tsx');
    expect(c).toContain('<DetailText text={s.error} />');
    expect(c).toContain('<DetailText text={note} />');
  });
});
