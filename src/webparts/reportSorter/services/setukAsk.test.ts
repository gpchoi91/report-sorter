import * as fs from 'fs';
import * as path from 'path';
import { Graph, GraphError, IDriveItem } from './graph';
import {
  ASK_DIR,
  ISetukAsk,
  SetukAskStore,
  askClass,
  askId,
  askYear,
  askProgress,
  buildAsks,
  doneFile,
  groupAskFiles,
  mergeAsk,
  parseAskName,
  recvFile
} from './setukAsk';
import { attendHtml } from './myClass';
import { featureTabs } from './guides';
import * as util from 'util';

// jest 환경에 없을 수 있어 Node 것을 씀
const G = global as unknown as { TextEncoder?: unknown; TextDecoder?: unknown };
if (!G.TextEncoder) G.TextEncoder = util.TextEncoder;
if (!G.TextDecoder) G.TextDecoder = util.TextDecoder;

/**
 * 1.72.0 세특 부탁 '✅ 작성했어요' 오류 상황 시험(사용자 요청: 기능마다 50개 이상).
 */

// ---------------------------------------------------------------- 가짜 Graph(앱 설정 폴더 안 파일)
interface IFile {
  item: IDriveItem;
  buf: ArrayBuffer;
}
// eslint-disable-next-line @typescript-eslint/explicit-function-return-type
function fake(o: { failUpload?: (rel: string) => Error | undefined; failList?: Error; failDownload?: (name: string) => Error | undefined; failDelete?: (name: string) => Error | undefined; noFolderId?: boolean } = {}) {
  const files: { [rel: string]: IFile } = {};
  const dirs: { [rel: string]: IDriveItem } = {};
  let seq = 0;
  const log: string[] = [];
  const enc = (x: unknown): ArrayBuffer => {
    const u = new TextEncoder().encode(typeof x === 'string' ? x : JSON.stringify(x));
    return u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
  };
  const g = {
    childAt: async (_d: string, _f: string, rel: string): Promise<IDriveItem | undefined> => {
      log.push(`childAt:${rel}`);
      return files[rel] ? files[rel].item : dirs[rel];
    },
    listChildren: async (_d: string, id: string): Promise<IDriveItem[]> => {
      if (o.failList) throw o.failList;
      const dir = Object.keys(dirs).find((k) => dirs[k].id === id);
      if (!dir) return [];
      return Object.keys(files)
        .filter((k) => k.indexOf(`${dir}/`) === 0 && k.slice(dir.length + 1).indexOf('/') < 0)
        .map((k) => files[k].item);
    },
    uploadAt: async (_d: string, _f: string, rel: string, data: ArrayBuffer): Promise<IDriveItem> => {
      const e = o.failUpload && o.failUpload(rel);
      if (e) throw e;
      const dir = rel.slice(0, rel.lastIndexOf('/'));
      if (!dirs[dir]) dirs[dir] = { id: `dir${++seq}`, name: dir, webUrl: '', folder: { childCount: 0 } };
      const name = rel.slice(rel.lastIndexOf('/') + 1);
      const item: IDriveItem = { id: files[rel] ? files[rel].item.id : `f${++seq}`, name, webUrl: '', lastModifiedDateTime: '2026-12-10T03:00:00Z' };
      files[rel] = { item, buf: data };
      log.push(`upload:${name}`);
      return item;
    },
    downloadItem: async (it: IDriveItem): Promise<ArrayBuffer> => {
      const e = o.failDownload && o.failDownload(it.name);
      if (e) throw e;
      const k = Object.keys(files).find((x) => files[x].item.id === it.id);
      if (!k) throw new GraphError(404, 'gone');
      return files[k].buf;
    },
    call: async (method: string, p: string): Promise<unknown> => {
      const m = /\/items\/([^/?]+)$/.exec(p);
      if (method === 'DELETE' && m) {
        const k = Object.keys(files).find((x) => files[x].item.id === m[1]);
        if (!k) throw new GraphError(404, 'gone');
        const e = o.failDelete && o.failDelete(files[k].item.name);
        if (e) throw e;
        delete files[k];
        log.push(`delete:${k.slice(k.lastIndexOf('/') + 1)}`);
        return undefined;
      }
      // 판과 함께 읽기(readJsonTagged): 내용 받기
      const c = /\/items\/([^/?]+)\/content$/.exec(p);
      if (method === 'GET' && c) {
        const k = Object.keys(files).find((x) => files[x].item.id === c[1]);
        if (!k) throw new GraphError(404, 'gone');
        const e = o.failDownload && o.failDownload(files[k].item.name);
        if (e) throw e;
        return files[k].buf;
      }
      throw new Error('모르는 요청 ' + method + ' ' + p);
    },
    // 판을 보고 쓰기(writeJsonIf): 이 가짜에는 판이 없어 그대로 바꿔 쓴다
    replaceContent: async (_d: string, id: string, data: ArrayBuffer): Promise<IDriveItem> => {
      const k = Object.keys(files).find((x) => files[x].item.id === id);
      if (!k) throw new GraphError(404, 'gone');
      const e = o.failUpload && o.failUpload(k);
      if (e) throw e;
      files[k] = { item: files[k].item, buf: data };
      log.push(`upload:${files[k].item.name}`);
      return files[k].item;
    },
    getItemByPath: async (): Promise<IDriveItem | undefined> => undefined
  };
  const put = (rel: string, x: unknown): void => {
    const dir = rel.slice(0, rel.lastIndexOf('/'));
    if (!dirs[dir]) dirs[dir] = { id: `dir${++seq}`, name: dir, webUrl: '', folder: { childCount: 0 } };
    files[rel] = { item: { id: `f${++seq}`, name: rel.slice(rel.lastIndexOf('/') + 1), webUrl: '', lastModifiedDateTime: '2026-12-11T01:00:00Z' }, buf: enc(x) };
  };
  const store = new SetukAskStore(g as unknown as Graph, o.noFolderId ? { driveId: 'd', path: '00. 앱 설정' } : { driveId: 'd', folderId: 'F' });
  return { g, files, dirs, log, store, put, names: (): string[] => Object.keys(files).map((k) => k.slice(k.lastIndexOf('/') + 1)).sort() };
}

const AT = new Date(2026, 11, 10, 9, 5, 7);
const A = (o: Partial<ISetukAsk> = {}): ISetukAsk => ({
  id: '20261210-090507-20105-abcd',
  at: AT.toISOString(),
  grade: 2,
  cls: 1,
  student: { id: '20105', name: '김철수' },
  kind: '전학',
  date: '2026-12-15',
  due: '2026-12-17',
  from: { name: '담임', email: 'hr@s.kr' },
  to: [
    { name: '국어쌤', email: 'kor@s.kr', subjects: ['국어'] },
    { name: '수학쌤', email: 'math@s.kr', subjects: ['수학', '동아리(동아리)'] }
  ],
  ...o
});
const KOR = { name: '국어쌤', email: 'kor@s.kr' };
const MATH = { name: '수학쌤', email: 'MATH@s.kr' };

// ---------------------------------------------------------------- 1. 번호·파일 이름
describe('세특 부탁 번호·파일 이름', () => {
  it('번호 = 날짜-시각-학번-글자4', () => expect(askId(AT, '20105', 'abcd')).toBe('20261210-090507-20105-abcd'));
  it('학번 앞에 다른 글자(26_20105)가 붙어도 끝 5자리', () => expect(askId(AT, 's26_20105', 'abcd')).toBe('20261210-090507-20105-abcd'));
  it('무작위 글자가 짧거나 이상해도 4글자', () => expect(askId(AT, '20105', '!a')).toMatch(/-axxx$/));
  it('무작위 글자는 소문자', () => expect(askId(AT, '20105', 'ABCD')).toMatch(/-abcd$/));
  it('번호에서 반', () => expect(askClass('20261210-090507-21203-abcd')).toEqual({ grade: 2, cls: 12, studentId: '21203' }));
  it('학년이 4면 반을 모름', () => expect(askClass('20261210-090507-40101-abcd')).toBeUndefined());
  it('반이 0이면 모름', () => expect(askClass('20261210-090507-20001-abcd')).toBeUndefined());
  it('모양이 다른 번호', () => expect(askClass('20261210-0905-20105-abcd')).toBeUndefined());
  it('전체 파일', () => expect(parseAskName('20261210-090507-20105-abcd.json')).toEqual({ id: '20261210-090507-20105-abcd', kind: 'main' }));
  it('받음 파일(메일 소문자)', () => expect(parseAskName('20261210-090507-20105-abcd 받음 KOR@s.kr.json')).toEqual({ id: '20261210-090507-20105-abcd', kind: 'recv', email: 'kor@s.kr' }));
  it('완료 파일', () => expect(parseAskName('20261210-090507-20105-abcd 완료 kor@s.kr.json')!.kind).toBe('done'));
  it('json이 아니면 무시', () => expect(parseAskName('20261210-090507-20105-abcd.xlsx')).toBeUndefined());
  it('메일 모양이 아니면 무시', () => expect(parseAskName('20261210-090507-20105-abcd 완료 kor.json')).toBeUndefined());
  it('모르는 말이면 무시', () => expect(parseAskName('20261210-090507-20105-abcd 취소 kor@s.kr.json')).toBeUndefined());
  it('번호 모양이 틀리면 무시', () => expect(parseAskName('2026-1210 받음 kor@s.kr.json')).toBeUndefined());
  it('파일 이름 만들기 ↔ 읽기 왕복', () => {
    expect(parseAskName(recvFile('20261210-090507-20105-abcd', ' Kor@S.kr '))!.email).toBe('kor@s.kr');
    expect(parseAskName(doneFile('20261210-090507-20105-abcd', 'kor@s.kr'))!.kind).toBe('done');
  });
  it('묶기: 폴더·모르는 파일은 빼고 번호별로', () => {
    const g = groupAskFiles([
      { id: '1', name: '20261210-090507-20105-abcd.json', webUrl: '' },
      { id: '2', name: '20261210-090507-20105-abcd 받음 kor@s.kr.json', webUrl: '' },
      { id: '3', name: '20261210-090507-20105-abcd 완료 kor@s.kr.json', webUrl: '' },
      { id: '4', name: 'readme.txt', webUrl: '' },
      { id: '5', name: '20261210-090507-20105-abcd.json', webUrl: '', folder: { childCount: 0 } }
    ]);
    expect(Object.keys(g)).toEqual(['20261210-090507-20105-abcd']);
    expect(g['20261210-090507-20105-abcd'].main!.id).toBe('1');
    expect(Object.keys(g['20261210-090507-20105-abcd'].recv)).toEqual(['kor@s.kr']);
    expect(Object.keys(g['20261210-090507-20105-abcd'].done)).toEqual(['kor@s.kr']);
  });
});

// ---------------------------------------------------------------- 2. 보낸 결과 → 부탁 기록
describe('buildAsks: 보낸 결과로 부탁 기록 만들기', () => {
  const item = (id: string, name: string, subject: string, kind = '전학', date = '2026-12-15'): { id: string; name: string; date: string; kind: string; periods: { subject: string }[] } => ({ id, name, date, kind, periods: [{ subject }] });
  const base = {
    at: AT,
    grade: 2,
    cls: 1,
    kind: '전학',
    due: '2026-12-17',
    from: { name: '담임', email: 'HR@s.kr' },
    students: [{ id: '20105', name: '김철수' }],
    rand: () => 'abcd'
  };
  it('한 학생, 선생님 둘', () => {
    const r = buildAsks({ ...base, targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '국어')] }, { name: '수학쌤', email: 'math@s.kr', items: [item('20105', '김철수', '수학')] }] });
    expect(r).toHaveLength(1);
    expect(r[0].to.map((t) => t.name)).toEqual(['국어쌤', '수학쌤']);
    expect(r[0].date).toBe('2026-12-15');
    expect(r[0].from.email).toBe('hr@s.kr');
  });
  it('메일 없는 분은 뺌', () => {
    const r = buildAsks({ ...base, targets: [{ name: 'x', email: '', items: [item('20105', '김철수', '국어')] }] });
    expect(r).toEqual([]);
  });
  it('메일 모양이 아니면 뺌', () => {
    expect(buildAsks({ ...base, targets: [{ name: 'x', email: 'abc', items: [item('20105', '김철수', '국어')] }] })).toEqual([]);
  });
  it('그 학생 과목이 없는 분은 뺌(다른 학생만 가르침)', () => {
    const r = buildAsks({ ...base, students: [{ id: '20105', name: '김철수' }, { id: '20106', name: '이영희' }], targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20106', '이영희', '국어')] }] });
    expect(r.map((a) => a.student.name)).toEqual(['이영희']);
  });
  it('같은 학번 다른 이름(번호 이어 씀)은 다른 학생', () => {
    const r = buildAsks({ ...base, students: [{ id: '20105', name: '김철수' }], targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '박영희', '국어')] }] });
    expect(r).toEqual([]);
  });
  it('종류가 다른 항목(결석)은 안 셈', () => {
    expect(buildAsks({ ...base, targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '국어', '결석')] }] })).toEqual([]);
  });
  it('같은 분이 두 줄(같은 이메일)이면 과목을 합침, 겹친 과목은 한 번', () => {
    const r = buildAsks({
      ...base,
      targets: [
        { name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '국어')] },
        { name: '국어쌤', email: 'KOR@s.kr', items: [item('20105', '김철수', '국어'), item('20105', '김철수', '독서')] }
      ]
    });
    expect(r[0].to).toEqual([{ name: '국어쌤', email: 'kor@s.kr', subjects: ['국어', '독서'] }]);
  });
  it('학생 둘이면 기록 둘, 번호가 겹치지 않음', () => {
    let k = 0;
    const r = buildAsks({
      ...base,
      rand: () => ['aaaa', 'aaaa', 'bbbb'][k++] || 'cccc',
      students: [{ id: '20105', name: '김철수' }, { id: '20105', name: '김철수2' }],
      targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '국어'), item('20105', '김철수2', '국어')] }]
    });
    expect(r).toHaveLength(2);
    expect(r[0].id).not.toBe(r[1].id);
  });
  it('학생 날짜가 비면 항목 날짜를 씀', () => {
    const r = buildAsks({ ...base, students: [{ id: '20105', name: '김철수', date: '' }], targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '국어', '전학', '2026-12-20')] }] });
    expect(r[0].date).toBe('2026-12-20');
  });
  it('과목 이름이 빈 항목은 안 셈', () => {
    expect(buildAsks({ ...base, targets: [{ name: '국어쌤', email: 'kor@s.kr', items: [item('20105', '김철수', '')] }] })).toEqual([]);
  });
  it('보낸 분이 없으면 기록 없음', () => expect(buildAsks({ ...base, targets: [] })).toEqual([]));
});

describe('mergeAsk·askProgress', () => {
  it('다시 보내기로 새 분이 늘면 add에 그 분만', () => {
    const m = mergeAsk(A({ to: [A().to[0]] }), A({ to: [A().to[0], A().to[1]] }));
    expect(m.ask.to).toHaveLength(2);
    expect(m.add.map((t) => t.name)).toEqual(['수학쌤']);
  });
  it('같은 분이면 과목만 합치고 add 없음', () => {
    const m = mergeAsk(A({ to: [{ ...A().to[0] }] }), A({ to: [{ name: '국어쌤', email: 'KOR@s.kr', subjects: ['독서'] }] }));
    expect(m.add).toEqual([]);
    expect(m.ask.to[0].subjects).toEqual(['국어', '독서']);
  });
  it('합쳐도 옛 기록을 바꾸지 않음', () => {
    const old = A({ to: [{ ...A().to[0], subjects: ['국어'] }] });
    mergeAsk(old, A({ to: [{ name: '국어쌤', email: 'kor@s.kr', subjects: ['독서'] }] }));
    expect(old.to[0].subjects).toEqual(['국어']);
  });
  it('쓴 분·안 쓴 분 나누기(메일 대소문자 무관)', () => {
    const p = askProgress({ ask: A({ to: [{ name: '국어쌤', email: 'KOR@s.kr', subjects: ['국어'] }, A().to[1]] }), done: { 'kor@s.kr': '2026-12-11T01:00:00Z' } });
    expect(p.done.map((t) => t.name)).toEqual(['국어쌤']);
    expect(p.pending.map((t) => t.name)).toEqual(['수학쌤']);
  });
  it('완료 표시 시각이 빈 글자여도 쓴 것으로 셈', () => {
    expect(askProgress({ ask: A(), done: { 'kor@s.kr': '' } }).done).toHaveLength(1);
  });
  it('받는 분이 아닌 완료 파일은 무시', () => {
    const p = askProgress({ ask: A(), done: { 'other@s.kr': 'x' } });
    expect(p.done).toEqual([]);
    expect(p.pending).toHaveLength(2);
  });
});

// ---------------------------------------------------------------- 3. 저장소
describe('SetukAskStore: 남기기·내 부탁·반 현황', () => {
  it('폴더가 아직 없으면 내 부탁·반 현황 모두 빈 목록', async () => {
    const f = fake();
    expect(await f.store.mine('kor@s.kr')).toEqual({ items: [], failed: 0 });
    expect(await f.store.ofClass(2, 1)).toEqual({ items: [], failed: 0 });
  });
  it('남기면 전체 파일 + 받는 분마다 파일', async () => {
    const f = fake();
    const r = await f.store.create([A()]);
    expect(r).toEqual({ saved: 1, failed: [] });
    expect(f.names()).toEqual(['20261210-090507-20105-abcd.json', '20261210-090507-20105-abcd 받음 kor@s.kr.json', '20261210-090507-20105-abcd 받음 math@s.kr.json'].sort());
  });
  it('같은 번호가 이미 있으면 덮지 않고 오류', async () => {
    const f = fake();
    await f.store.create([A()]);
    await expect(f.store.create([A({ due: '2027-01-01' })])).rejects.toThrow('이미 있습니다');
  });
  it('받는 분 파일 하나가 실패하면 그 분 이름을 돌려줌(나머지는 남김)', async () => {
    const f = fake({ failUpload: (rel) => (rel.indexOf('math') >= 0 ? new GraphError(500, '서버') : undefined) });
    const r = await f.store.create([A()]);
    expect(r.failed).toEqual(['수학쌤(김철수)']);
    expect(f.names()).toHaveLength(2);
  });
  it('전체 파일이 실패하면 오류(받는 분 파일도 안 만듦)', async () => {
    const f = fake({ failUpload: () => new GraphError(403, '권한') });
    await expect(f.store.create([A()])).rejects.toThrow();
    expect(f.names()).toEqual([]);
  });
  it('내 부탁: 받은 분만 보이고 과목은 내 몫', async () => {
    const f = fake();
    await f.store.create([A()]);
    const m = await f.store.mine('MATH@s.kr');
    expect(m.items).toHaveLength(1);
    expect(m.items[0].subjects).toEqual(['수학', '동아리(동아리)']);
    expect(m.items[0].doneAt).toBeUndefined();
    expect((await f.store.mine('other@s.kr')).items).toEqual([]);
  });
  it('내 부탁: 메일이 비면 빈 목록', async () => {
    const f = fake();
    await f.store.create([A()]);
    expect((await f.store.mine('')).items).toEqual([]);
  });
  it('내 부탁: 마감 빠른 것부터', async () => {
    const f = fake();
    await f.store.create([A({ id: '20261210-090507-20105-aaaa', due: '2026-12-20' }), A({ id: '20261210-090507-20106-bbbb', student: { id: '20106', name: '이영희' }, due: '2026-12-12' })]);
    expect((await f.store.mine('kor@s.kr')).items.map((x) => x.student.name)).toEqual(['이영희', '김철수']);
  });
  it('내 부탁: 전체 파일이 지워졌으면(담임이 지우다 멈춤) 안 보임', async () => {
    const f = fake();
    await f.store.create([A()]);
    delete f.files[`${ASK_DIR}/20261210-090507-20105-abcd.json`];
    expect((await f.store.mine('kor@s.kr')).items).toEqual([]);
  });
  it('내 부탁: 깨진 파일은 빼고 failed로 셈', async () => {
    const f = fake();
    await f.store.create([A()]);
    f.put(`${ASK_DIR}/${recvFile('20261210-090507-20105-abcd', 'kor@s.kr')}`, '{깨짐');
    const m = await f.store.mine('kor@s.kr');
    expect(m).toEqual({ items: [], failed: 1 });
  });
  it('내 부탁: 다른 번호의 내용이 들어 있으면(잘못 복사) 깨진 것으로', async () => {
    const f = fake();
    await f.store.create([A()]);
    f.put(`${ASK_DIR}/${recvFile('20261210-090507-20105-abcd', 'kor@s.kr')}`, { id: 'other', student: { id: '1', name: 'x' }, subjects: [] });
    expect((await f.store.mine('kor@s.kr')).failed).toBe(1);
  });
  it('내 부탁: 내려받기 실패도 failed로', async () => {
    const f = fake({ failDownload: (n) => (n.indexOf('받음') >= 0 ? new GraphError(500, 'x') : undefined) });
    await f.store.create([A()]);
    expect((await f.store.mine('kor@s.kr')).failed).toBe(1);
  });
  it('폴더 읽기 실패는 오류로(화면에 다시 시도)', async () => {
    const f = fake({ failList: new GraphError(503, '잠시') });
    await f.store.create([A()]).catch(() => undefined);
    await expect(f.store.mine('kor@s.kr')).rejects.toThrow();
  });
  it('반 현황: 그 반 번호만, 최근 것부터', async () => {
    const f = fake();
    await f.store.create([
      A({ id: '20261201-090507-20105-aaaa' }),
      A({ id: '20261210-090507-20107-bbbb', student: { id: '20107', name: '박' } }),
      A({ id: '20261210-090507-20201-cccc', grade: 2, cls: 2, student: { id: '20201', name: '다른반' } })
    ]);
    const r = await f.store.ofClass(2, 1);
    expect(r.items.map((x) => x.ask.student.name)).toEqual(['박', '김철수']);
  });
  it('반 현황: 10반 이상(21203)도 맞게', async () => {
    const f = fake();
    await f.store.create([A({ id: '20261210-090507-21203-aaaa', cls: 12, student: { id: '21203', name: '십이반' } })]);
    expect((await f.store.ofClass(2, 12)).items).toHaveLength(1);
    expect((await f.store.ofClass(2, 1)).items).toHaveLength(0);
  });
  it('반 현황: 깨진 전체 파일은 failed', async () => {
    const f = fake();
    f.put(`${ASK_DIR}/20261210-090507-20105-abcd.json`, '[]');
    expect(await f.store.ofClass(2, 1)).toEqual({ items: [], failed: 1 });
  });
  it('folderId 없이 경로만 있어도 폴더가 없으면 빈 목록', async () => {
    const f = fake({ noFolderId: true });
    expect((await f.store.ofClass(2, 1)).items).toEqual([]);
  });
});

describe('SetukAskStore: ✅ 작성했어요·되돌리기·지우기·받는 분 더하기', () => {
  it('누르면 완료 파일이 생기고 반 현황에 보임', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, KOR);
    const r = await f.store.ofClass(2, 1);
    const p = askProgress(r.items[0]);
    expect(p.done.map((t) => t.name)).toEqual(['국어쌤']);
    expect(p.pending.map((t) => t.name)).toEqual(['수학쌤']);
    expect((await f.store.mine('kor@s.kr')).items[0].doneAt).toBeTruthy();
  });
  it('메일 대소문자가 달라도 같은 분', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, MATH);
    expect(askProgress((await f.store.ofClass(2, 1)).items[0]).done.map((t) => t.name)).toEqual(['수학쌤']);
  });
  it('두 번 눌러도 파일은 하나, 처음 시각 유지', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, KOR);
    const n = f.log.filter((x) => x.indexOf('upload:') === 0).length;
    const at = await f.store.markDone(A().id, KOR);
    expect(f.log.filter((x) => x.indexOf('upload:') === 0).length).toBe(n);
    expect(at).toBe('2026-12-10T03:00:00Z');
  });
  it('받은 분이 아니면 표시 못 함', async () => {
    const f = fake();
    await f.store.create([A()]);
    await expect(f.store.markDone(A().id, { name: '남', email: 'x@s.kr' })).rejects.toThrow('받은 분이 아니라');
  });
  it('부탁이 지워졌으면 표시 못 함(안내 문구)', async () => {
    const f = fake();
    await expect(f.store.markDone(A().id, KOR)).rejects.toThrow('담임 선생님이 지웠습니다');
  });
  it('메일을 모르면 표시 못 함', async () => {
    const f = fake();
    await f.store.create([A()]);
    await expect(f.store.markDone(A().id, { name: 'x', email: ' ' })).rejects.toThrow('계정 메일');
  });
  it('완료 파일 쓰기가 실패하면 오류(표시 안 된 것으로)', async () => {
    const f = fake({ failUpload: (rel) => (rel.indexOf('완료') >= 0 ? new GraphError(403, '권한') : undefined) });
    await f.store.create([A()]);
    await expect(f.store.markDone(A().id, KOR)).rejects.toThrow();
    expect(askProgress((await f.store.ofClass(2, 1)).items[0]).done).toEqual([]);
  });
  it('되돌리기 = 완료 파일 지움', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, KOR);
    await f.store.undoDone(A().id, KOR);
    expect(askProgress((await f.store.ofClass(2, 1)).items[0]).done).toEqual([]);
  });
  it('누르지 않았는데 되돌리기 → 아무 일 없음', async () => {
    const f = fake();
    await f.store.create([A()]);
    await expect(f.store.undoDone(A().id, KOR)).resolves.toBeUndefined();
  });
  it('한 분의 되돌리기가 다른 분 표시를 지우지 않음', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, KOR);
    await f.store.markDone(A().id, MATH);
    await f.store.undoDone(A().id, KOR);
    expect(askProgress((await f.store.ofClass(2, 1)).items[0]).done.map((t) => t.name)).toEqual(['수학쌤']);
  });
  it('지우기 = 그 번호 파일 모두(전체 파일은 마지막), 다른 부탁은 그대로', async () => {
    const f = fake();
    await f.store.create([A(), A({ id: '20261210-090507-20106-zzzz', student: { id: '20106', name: '이' } })]);
    await f.store.markDone(A().id, KOR);
    const n = await f.store.remove(A().id);
    expect(n).toBe(4);
    expect(f.log.filter((x) => x.indexOf('delete:') === 0).pop()).toBe('delete:20261210-090507-20105-abcd.json');
    expect(f.names().every((x) => x.indexOf('20106') >= 0)).toBe(true);
  });
  it('없는 번호 지우기 → 0', async () => {
    const f = fake();
    expect(await f.store.remove(A().id)).toBe(0);
  });
  it('지우다 받는 분 파일에서 실패하면 전체 파일은 남김(다시 누르면 이어서)', async () => {
    const f = fake({ failDelete: (n) => (n.indexOf('math') >= 0 ? new GraphError(500, 'x') : undefined) });
    await f.store.create([A()]);
    await expect(f.store.remove(A().id)).rejects.toThrow();
    expect(f.names()).toContain('20261210-090507-20105-abcd.json');
  });
  it('지운 뒤 받은 분 화면에서 사라짐', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.remove(A().id);
    expect((await f.store.mine('kor@s.kr')).items).toEqual([]);
  });
  it('받는 분 더하기: 새 분 파일만 쓰고 전체 파일 갱신', async () => {
    const f = fake();
    await f.store.create([A({ to: [A().to[0]] })]);
    const r = await f.store.extend(A());
    expect(r.failed).toEqual([]);
    expect((await f.store.mine('math@s.kr')).items).toHaveLength(1);
    expect((await f.store.ofClass(2, 1)).items[0].ask.to).toHaveLength(2);
  });
  it('받는 분 더하기: 그사이 지워진 부탁이면 다시 만들지 않음', async () => {
    const f = fake();
    await expect(f.store.extend(A())).rejects.toThrow('지웠습니다');
    expect(f.names()).toEqual([]);
  });
});

// ---------------------------------------------------------------- 4. 채팅 글·화면 연결
describe('세특 부탁 채팅 글·화면', () => {
  const r = { name: '국어쌤', email: 'kor@s.kr', items: [{ id: '20105', name: '김철수', date: '2026-12-15', kind: '전학' as const, periods: [{ subject: '국어' }] }] };
  it('세특 부탁이면 작성했어요 안내 + 처음 화면 링크', () => {
    const h = attendHtml(r, { by: '2학년 1반', appName: '편의 기능', setukDue: '2026-12-17', doneLink: 'https://x/app?feature=today' });
    expect(h).toContain('작성했어요');
    expect(h).toContain('href="https://x/app?feature=today"');
  });
  it('링크가 없으면 앱 이름으로 안내', () => {
    const h = attendHtml(r, { by: '2학년 1반', appName: '편의 기능', setukDue: '2026-12-17' });
    expect(h).toContain('편의 기능 앱 처음 화면');
  });
  it('세특 부탁을 끄면 안내 없음', () => {
    expect(attendHtml(r, { by: '2학년 1반', appName: '편의 기능', doneLink: 'https://x' })).not.toContain('작성했어요');
  });
  it('링크의 따옴표·꺾쇠는 바꿔 넣음', () => {
    const h = attendHtml(r, { by: '2학년 1반', appName: '앱', setukDue: '2026-12-17', doneLink: 'https://x/"><script>' });
    expect(h).not.toContain('<script>');
  });
  const read = (p: string): string => fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter', p), 'utf8');
  it('알림 보내기는 실제로 보낸 분만 기록에 넣고, 다시 보내면 받는 분만 더함', () => {
    const src = read('components/MyClassNotify.tsx');
    expect(src).toMatch(/sentNow\.push\(f\.t\)/);
    // 기록은 보낸 때 내용(사본)으로만(C-3: 보낸 뒤 화면을 바꿔도 다른 내용이 기록되지 않게)
    expect(src).toMatch(/const r = await saveAsks\(snap\)/);
    expect(src).toMatch(/joinAskSnapshot\(cur, snap\)/);
    expect(src).toMatch(/mergeAsk\(old, a\)/);
  });
  it('처음 화면 맨 위 세특 부탁 칸(오늘 한눈에를 접거나 꺼도 보임, 받았을 때만)', () => {
    expect(read('components/ReportSorter.tsx')).toMatch(/<SetukAskBox graph=\{props\.graph\}/);
    expect(read('components/TodayCard.tsx')).not.toMatch(/SetukAskBox|'setuk'/);
    expect(read('components/SetukAskBox.tsx')).toMatch(/if \(!show\.length\) return null/);
  });
  it('우리 반에 세특 부탁 현황 탭', () => {
    expect(read('components/MyClassView.tsx')).toMatch(/tab === 'asks' && <MyClassAsks/);
    // 탭 이름은 기본 탭 목록에서(관리자가 이름을 안 바꿨을 때) 그대로 보인다(R2C-18: 소스 글자 대신 동작)
    expect(featureTabs('myclass').find((t) => t.key === 'asks')).toEqual({ key: 'asks', name: '세특 부탁 현황' });
  });
});

// ---------------------------------------------------------------- 5. 검토 1회차 보강
describe('검토 1회차 보강: 학년도·주소 둘·반 확인·다시 보내기', () => {
  it('번호의 학년도: 3월부터 그해, 1~2월은 앞 해', () => {
    expect(askYear('20270302-090000-20105-abcd')).toBe(2027);
    expect(askYear('20270228-090000-20105-abcd')).toBe(2026);
    expect(askYear('x')).toBeNaN();
  });
  it('반 현황·내 부탁은 그 학년도 것만(내년 같은 2-1에 작년 부탁이 안 보임)', async () => {
    const f = fake();
    await f.store.create([A({ id: '20260510-090000-20105-aaaa' }), A({ id: '20270310-090000-20105-bbbb' })]);
    expect((await f.store.ofClass(2, 1, 2027)).items.map((x) => x.ask.id)).toEqual(['20270310-090000-20105-bbbb']);
    expect((await f.store.mine('kor@s.kr', 2026)).items.map((x) => x.id)).toEqual(['20260510-090000-20105-aaaa']);
    expect((await f.store.ofClass(2, 1)).items).toHaveLength(2);
  });
  it('메일과 로그인 주소가 다른 분: 둘 중 하나로 받은 부탁을 찾음', async () => {
    const f = fake();
    await f.store.create([A()]);
    expect((await f.store.mine(['teacher.kor@mail.kr', 'kor@s.kr'])).items).toHaveLength(1);
  });
  it('주소 둘이 같거나 비어도 한 번만', async () => {
    const f = fake();
    await f.store.create([A()]);
    expect((await f.store.mine(['kor@s.kr', 'KOR@s.kr', ''])).items).toHaveLength(1);
    expect((await f.store.mine(['', ''])).items).toEqual([]);
  });
  it('작성했어요: 받은 쪽 주소(alt)로 완료 파일을 만듦', async () => {
    const f = fake();
    await f.store.create([A()]);
    await f.store.markDone(A().id, { name: '국어쌤', email: 'teacher.kor@mail.kr', alt: 'kor@s.kr' });
    expect(f.names()).toContain(doneFile(A().id, 'kor@s.kr'));
    await f.store.undoDone(A().id, { email: 'teacher.kor@mail.kr', alt: 'kor@s.kr' });
    expect(f.names()).not.toContain(doneFile(A().id, 'kor@s.kr'));
  });
  it('학번이 이 반 모양이 아니면 기록을 만들지 않음(4자리·다른 반)', () => {
    const t = [{ name: '국어쌤', email: 'kor@s.kr', items: [{ id: '2105', name: '김', date: '', kind: '전학', periods: [{ subject: '국어' }] }, { id: '20201', name: '이', date: '', kind: '전학', periods: [{ subject: '국어' }] }] }];
    const r = buildAsks({ at: AT, grade: 2, cls: 1, kind: '전학', due: '2026-12-17', from: KOR, students: [{ id: '2105', name: '김' }, { id: '20201', name: '이' }], targets: t, rand: () => 'abcd' });
    expect(r).toEqual([]);
  });
  it('다시 보내기(extend)는 지난번에 못 쓴 받는 분 파일도 다시 씀', async () => {
    let fail = true;
    const f = fake({ failUpload: (rel) => (fail && rel.indexOf('받음 math') >= 0 ? new GraphError(500, 'x') : undefined) });
    expect((await f.store.create([A()])).failed).toHaveLength(1);
    fail = false;
    await f.store.extend(A());
    expect((await f.store.mine('math@s.kr')).items).toHaveLength(1);
  });
  it('다시 보내면 마감일이 새 것으로 바뀌고 받는 분 파일에도 반영', async () => {
    const f = fake();
    await f.store.create([A()]);
    const m = mergeAsk(A(), A({ due: '2026-12-24' }));
    expect(m.ask.due).toBe('2026-12-24');
    await f.store.extend(m.ask);
    expect((await f.store.mine('kor@s.kr')).items[0].due).toBe('2026-12-24');
  });
  it('알림 화면은 같은 이름 선생님을 기록에서 빼고, 다시 열어도 같은 학생 부탁을 찾아 이어 씀', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/MyClassNotify.tsx'), 'utf8');
    expect(src).toMatch(/shared: t\.shared/);
    expect(src).toMatch(/asksFromSnapshot\(snap, new Date\(\)\)/);
    expect(src).toMatch(/asksRef\.current\[k\] \|\| findOld\(a\)/);
  });
  it('처음 화면 칸은 읽기 실패 때 숨기지 않고 다시 시도 줄을 보이며(2회차 C-16) 두 주소로 찾음', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/SetukAskBox.tsx'), 'utf8');
    expect(src).not.toMatch(/if \(err\) return null/);
    expect(src).toMatch(/불러오지 못했습니다[\s\S]*다시 시도/);
    expect(src).toMatch(/\.mine\(\[email, alt\], currentSchoolYear\(\)\)/);
  });
});

describe('검토 2회차 보강', () => {
  it('앞 학년도 부탁 중 아직 안 쓴 것은 새 학년도에도 받은 분에게 보임, 쓴 것은 안 보임', async () => {
    const f = fake();
    await f.store.create([A({ id: '20270220-090000-20105-aaaa' }), A({ id: '20270221-090000-20106-bbbb', student: { id: '20106', name: '이' } })]);
    await f.store.markDone('20270221-090000-20106-bbbb', KOR);
    expect((await f.store.mine('kor@s.kr', 2027)).items.map((x) => x.id)).toEqual(['20270220-090000-20105-aaaa']);
    expect((await f.store.mine('kor@s.kr', 2028)).items).toEqual([]);
  });
  it('같은 이름 선생님께 가는 채팅에는 작성했어요 안내를 넣지 않음', () => {
    const r = { name: '국어쌤', email: 'kor@s.kr', items: [{ id: '20105', name: '김철수', date: '2026-12-15', kind: '전학' as const, periods: [{ subject: '국어' }] }] };
    const h = attendHtml(r, { by: '2학년 1반', appName: '앱', setukDue: '2026-12-17', doneLink: 'https://x', noDoneHint: true });
    expect(h).toContain('세특 작성 부탁');
    expect(h).not.toContain('작성했어요');
  });
  it('알림 화면: 기존 부탁을 못 읽으면 기록을 미루고, 기록만 다시 남기기 단추', () => {
    const src = fs.readFileSync(path.join(__dirname, '../../../../src/webparts/reportSorter/components/MyClassNotify.tsx'), 'utf8');
    expect(src).toMatch(/return \{ warn: notes\.join\(' '\), saved: 0, retry: true \}/);
    expect(src).toMatch(/🔁 기록만 다시 남기기/);
    expect(src).toMatch(/noDoneHint: t\.shared > 0/);
  });
});
