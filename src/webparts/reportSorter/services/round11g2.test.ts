// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 11회차 g2 시험(모두 동작 시험, 학생·선생님 이름은 모두 지어낸 값):
 *  - R11C-2: 다른 곳에서 이미 지운 상담 기록을 지우면 'DETAIL_BEHIND_STOP' 대신 COUNSEL_GONE_STOP, 이때도 파일을 쓰지 않음.
 *    옛 내용이 잠깐 오면 기다렸다 다시 읽어 그 하나만 지움. 다른 기록이 빠져 있으면 예전처럼 멈춤(가짜 SharePoint로 실제 저장 흐름)
 *  - R11F-10: 붙여 넣은 제어 문자·￾가 든 상담 기록도 저장·다시 읽기·다음 저장이 멈추지 않음
 *  - R11U-2: 열린 창의 학생을 새 목록에서 다시 찾기(reopenStudent)
 *  - R11C-7: '정식 이름 확인 필요'는 정식 이름 칸이 아님(이어받음)
 *  - R11C-8: 한 낱말 짧은 정식 이름은 확인(name-weak)
 *  - R11F-11: 학생 명단 맞추기 꺼짐 안내 닫기
 *  - R11U-16·R11U-17·R11F-3·R11F-5·R10U-2 남은 것: 글
 */
import { Graph, IDriveItem } from './graph';
import { IStoreLocation } from './store';
import { ICounsel, IStudentDetail, cleanCellText, counselKey, removeOneCounsel, reopenStudent } from './myClass';
import {
  COUNSEL_GONE_STOP,
  DETAIL_BEHIND_STOP,
  DetailRead,
  detailBook,
  needsDetailReload,
  readDetail,
  readDetailForSave,
  saveDetail
} from './myClassStore';
import { hasFormalLabel, formalNoteIssue } from './studentName';
import { IStudent, classifyPath } from './classify';
import { formalCarryText, planSenCarry, readStudents, rowsForSheet, studentRecords } from './newYear';
import { ROSTER_OFF_KEEP_BUTTON, ROSTER_OFF_NOTE, runnerDowngradeText, rosterOffNoteShown } from './graphRunner';
import { CHANGES_241_NOTE, DEPLOY_ORDER, FLOW_FIRST_NOTE, ROLLBACK_24_NOTE, RUNNER_REPREPARE_NOTE, YEAR_STEPS } from './yearChecklist';
import { handoverFacts } from './handoverDoc';
import { GUIDES } from './guides';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';
import * as fs from 'fs';
import * as path from 'path';

const ROOT = path.join(__dirname, '../../../..');
const readRoot = (rel: string): string => fs.readFileSync(path.join(ROOT, rel), 'utf8');

// ---------------------------------------------------------------- 가짜 SharePoint(10회차 g3 시험과 같은 꼴)

const loc: IStoreLocation = { driveId: 'd', folderId: 'ROOT' };
const stu: IStudentDetail[] = [
  { id: '20101', grade: 2, cls: 1, num: 1, name: '가나다' },
  { id: '20102', grade: 2, cls: 1, num: 2, name: '라마바' }
];
const C = (text: string): ICounsel => ({ date: '2026-12-15', id: '20101', name: '가나다', kind: '학업', text, by: '담임' });

async function bodyBytes(b: unknown): Promise<ArrayBuffer> {
  if (b instanceof ArrayBuffer || Object.prototype.toString.call(b) === '[object ArrayBuffer]') return new Uint8Array(b as ArrayBuffer).slice().buffer;
  if (ArrayBuffer.isView(b)) return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  return (b as Blob).arrayBuffer();
}

interface IServer {
  versions: ArrayBuffer[];
  /** 내려받기가 이 판 내용을 준다(옛 내용) */
  staleAt?: number;
  /** 옛 내용을 이만큼 준 뒤에는 지금 판을 준다(undefined면 계속) */
  staleTimes?: number;
  puts: number;
  downloads: number;
}

const json = (body: unknown, status = 200): Response =>
  ({
    ok: status >= 200 && status < 300,
    status,
    statusText: '',
    headers: { get: (k: string) => (k === 'Content-Type' ? 'application/json' : null) },
    json: async () => body,
    arrayBuffer: async () => new ArrayBuffer(0)
  }) as unknown as Response;
const bin = (b: ArrayBuffer): Response =>
  ({
    ok: true,
    status: 200,
    statusText: '',
    headers: { get: (k: string) => (k === 'Content-Type' ? 'application/octet-stream' : null) },
    json: async () => ({}),
    arrayBuffer: async () => b.slice(0)
  }) as unknown as Response;

/** 학생 상세 2-1 파일 하나만 있는 가짜 SharePoint. 옛 내용을 줄 때는 content API도 옛 내용(크기 확인으로 못 거름) */
function fakeSharePoint(first: ArrayBuffer): { srv: IServer; fetch: jest.Mock } {
  const srv: IServer = { versions: [first], puts: 0, downloads: 0 };
  const ver = (): number => srv.versions.length - 1;
  const body = (): ArrayBuffer => {
    if (srv.staleAt === undefined) return srv.versions[ver()];
    if (srv.staleTimes !== undefined) {
      if (srv.staleTimes <= 0) return srv.versions[ver()];
      srv.staleTimes--;
    }
    return srv.versions[srv.staleAt];
  };
  const item = (): IDriveItem => ({
    id: 'F',
    name: '학생 상세 2-1.xlsx',
    webUrl: '',
    eTag: `"{F},${ver()}"`,
    cTag: `"c:{F},${ver()}"`,
    '@microsoft.graph.downloadUrl': `https://dl.example/F?v=${ver()}&t=${Math.random()}`
  });
  const f = jest.fn(async (u: unknown, init?: RequestInit) => {
    const url = String(u);
    const method = ((init && init.method) || 'GET').toUpperCase();
    if (url.indexOf('https://dl.example/F') === 0) {
      srv.downloads++;
      return bin(body());
    }
    if (method === 'GET' && /\/items\/ROOT:/.test(url)) return /%ED%95%99%EC%83%9D%20%EC%83%81%EC%84%B8%202-1/.test(url) ? json(item()) : json({}, 404);
    if (method === 'GET' && /\/items\/F\/content$/.test(url)) return bin(body());
    if (method === 'PUT' && /\/items\/F\/content$/.test(url)) {
      const want = ((init && init.headers) as Record<string, string>)['If-Match'];
      if (want !== item().eTag) return json({ error: { code: 'notAllowed', message: 'precondition' } }, 412);
      srv.versions.push(await bodyBytes(init && init.body));
      srv.puts++;
      const v = ver();
      return json({ id: 'F', name: '학생 상세 2-1.xlsx', webUrl: '', eTag: `"{F},${v}"`, cTag: `"c:{F},${v}"` });
    }
    return json({ error: { message: `모르는 요청 ${method} ${url}` } }, 400);
  });
  return { srv, fetch: f };
}

/** CounselSheet.write와 같은 순서: 저장 직전 다시 읽고(화면과 견줌, 지우기면 지울 기록도 넘김), 고쳐 저장하고, 화면을 저장한 것으로 */
async function counselWrite(graph: Graph, screen: DetailRead | undefined, fn: (l: ICounsel[]) => ICounsel[], removing?: ICounsel): Promise<DetailRead> {
  const latest = await readDetailForSave(graph, loc, 2026, 2, 1, 'counsel', screen, [0, 0], removing);
  if (latest.state !== 'ok') throw new Error('파일 없음');
  const next = fn(latest.counsels);
  const it = await saveDetail(graph, loc, 2026, 2, 1, latest.students, next, latest.item, { others: latest.others, raw: latest.raw });
  return { ...latest, counsels: next, item: it };
}
/** CounselSheet.remove와 같은 지우기 */
const counselRemove = (graph: Graph, screen: DetailRead | undefined, c: ICounsel): Promise<DetailRead> =>
  counselWrite(
    graph,
    screen,
    (l) => {
      const next = removeOneCounsel(l, c);
      if (!next) throw new Error(COUNSEL_GONE_STOP);
      return next;
    },
    c
  );

const texts = (d: DetailRead): string[] => (d.state === 'ok' ? d.counsels.map((c) => c.text).sort() : []);
const fileTexts = async (): Promise<string[]> => texts(await readDetail(new Graph({ getToken: async () => 't' }), loc, 2026, 2, 1));

describe('R11C-2 상담 기록 지우기: 이미 지운 기록은 원인에 맞게 알리고, 어느 경우에도 다른 기록을 잃지 않음', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  it('다른 기기에서 이미 지운 기록을 지우면 COUNSEL_GONE_STOP(파일 다시 읽기 안내), 파일은 그대로', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, [C('1'), C('2'), C('3')]));
    global.fetch = fetch as unknown as typeof global.fetch;
    const mine = new Graph({ getToken: async () => 't' });
    const screen = await readDetail(mine, loc, 2026, 2, 1);
    // 공동 담임(다른 기기)이 2를 먼저 지움
    const other = new Graph({ getToken: async () => 't' });
    await counselRemove(other, await readDetail(other, loc, 2026, 2, 1), C('2'));
    const putsBefore = srv.puts;
    await expect(counselRemove(mine, screen, C('2'))).rejects.toThrow(COUNSEL_GONE_STOP);
    expect(srv.puts).toBe(putsBefore);
    expect(await fileTexts()).toEqual(['1', '3']);
    // 지우기용 끝맺음: '다시 저장' 대신 '다시 지워 주세요', 그래도 '파일 다시 읽기' 링크가 붙음(R11U-8)
    expect(COUNSEL_GONE_STOP).toContain('다시 지워 주세요');
    expect(COUNSEL_GONE_STOP).not.toContain('다시 저장해 주세요');
    expect(needsDetailReload(COUNSEL_GONE_STOP)).toBe(true);
  });

  it('지울 기록 말고 다른 기록도 파일에 없으면(옛 내용) 예전처럼 DETAIL_BEHIND_STOP으로 멈추고 쓰지 않음', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    for (const t of ['1', '2', '3']) screen = await counselWrite(graph, screen, (l) => [C(t)].concat(l));
    // 내려받기가 계속 처음(기록 없던) 판을 줌. 이 Graph가 올린 판 기억도 비운 다른 Graph로 지움(다른 탭 등)
    srv.staleAt = 0;
    const fresh = new Graph({ getToken: async () => 't' });
    const putsBefore = srv.puts;
    await expect(counselRemove(fresh, screen, C('2'))).rejects.toThrow(DETAIL_BEHIND_STOP({ counsels: 3, students: 0 }));
    expect(srv.puts).toBe(putsBefore);
    srv.staleAt = undefined;
    expect(await fileTexts()).toEqual(['1', '2', '3']);
  });

  it('지울 기록이 빠진 옛 내용이 잠깐만 오면 기다렸다 다시 읽어 그 하나만 지움', async () => {
    const { srv, fetch } = fakeSharePoint(await detailBook(stu, [C('1')]));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    screen = await counselWrite(graph, screen, (l) => [C('2')].concat(l));
    // 2를 쓴 직후 2를 지움: 다른 Graph라 올린 판 기억이 없고, 첫 읽기는 2가 없는 옛 내용(0판)
    srv.staleAt = 0;
    srv.staleTimes = 1;
    const fresh = new Graph({ getToken: async () => 't' });
    screen = await counselRemove(fresh, screen, C('2'));
    expect(texts(screen)).toEqual(['1']);
    expect(await fileTexts()).toEqual(['1']);
  });

  it('보통 지우기: 같은 기록이 둘이어도 하나만 지움', async () => {
    const { fetch } = fakeSharePoint(await detailBook(stu, [C('1'), C('2'), C('2')]));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    const screen = await counselRemove(graph, await readDetail(graph, loc, 2026, 2, 1), C('2'));
    expect(texts(screen)).toEqual(['1', '2']);
    expect(await fileTexts()).toEqual(['1', '2']);
  });
});

describe('R11F-10 붙여 넣은 제어 문자가 든 상담 기록', () => {
  const realFetch = global.fetch;
  afterEach(() => {
    global.fetch = realFetch;
  });

  it('cleanCellText: 제어 문자·\\uFFFE·\\uFFFF는 빼고, 탭·줄바꿈·이모지는 남기고, 짝 없는 반쪽 글자는 �', () => {
    expect(cleanCellText('가\u0001나\u0008다\u001F라\u007F마\u0085바')).toBe('가나다라마바');
    expect(cleanCellText('a￾b￿c')).toBe('abc');
    expect(cleanCellText('줄\n바꿈\t탭\r')).toBe('줄\n바꿈\t탭\r');
    expect(cleanCellText('웃음😀')).toBe('웃음😀');
    expect(cleanCellText('반쪽\uD83D끝')).toBe('반쪽�끝');
    expect(counselKey(C('상담\u0001 내용'))).toBe(counselKey(C('상담내용')));
  });

  it('제어 문자·\\uFFFE가 든 글을 저장해도 파일을 다시 읽을 수 있고, 다음 저장이 멈추지 않음', async () => {
    const { fetch } = fakeSharePoint(await detailBook(stu, []));
    global.fetch = fetch as unknown as typeof global.fetch;
    const graph = new Graph({ getToken: async () => 't' });
    let screen = await readDetail(graph, loc, 2026, 2, 1);
    // 화면에는 붙여 넣은 그대로 들고 있음(정리 전)
    screen = await counselWrite(graph, screen, (l) => [C('붙여\u0001넣은￾ 글')].concat(l));
    const file = await readDetail(new Graph({ getToken: async () => 't' }), loc, 2026, 2, 1);
    expect(texts(file)).toEqual(['붙여넣은 글']);
    // 다른 Graph(올린 판 기억 없음)로 다음 저장: 화면의 정리 전 글도 같은 기록으로 봄
    const fresh = new Graph({ getToken: async () => 't' });
    const after = await counselWrite(fresh, screen, (l) => [C('다음')].concat(l));
    expect(texts(after)).toEqual(['다음', '붙여넣은 글']);
    expect(await fileTexts()).toEqual(['다음', '붙여넣은 글']);
  });
});

describe('R11U-2 열린 창의 학생을 새 목록에서 다시 찾기', () => {
  type S = { id: string; name: string; staleOf?: string; phone?: string };
  it('같은 학생이면 새 값(전화 등), 이름이 바뀐 같은 학번 한 명이면 renamed, 없으면 못 찾음', () => {
    const open: S = { id: '20103', name: '가상학생', phone: '010-0000-0001' };
    expect(reopenStudent<S>([{ id: '20103', name: '가상학생', phone: '010-0000-0002' }], open)).toEqual({ s: { id: '20103', name: '가상학생', phone: '010-0000-0002' } });
    expect(reopenStudent<S>([{ id: '20103', name: '새이름학생' }], open)).toEqual({ s: { id: '20103', name: '새이름학생' }, renamed: true });
    expect(reopenStudent<S>([{ id: '20104', name: '가상학생' }], open)).toEqual({});
  });
  it('명단 학생과 상세 줄만 남은 학생(staleOf)은 섞지 않고, 같은 학번 후보가 둘이면 고르지 않음', () => {
    const roster: S = { id: '20103', name: '가상학생' };
    const stale: S = { id: '20103', name: '옛학생', staleOf: '가상학생' };
    expect(reopenStudent<S>([roster, stale], stale)).toEqual({ s: stale });
    expect(reopenStudent<S>([roster, { ...stale, name: '옛학생2' }], stale)).toEqual({ s: { ...stale, name: '옛학생2' }, renamed: true });
    expect(reopenStudent<S>([{ id: '20103', name: 'A학생' }, { id: '20103', name: 'B학생' }], roster)).toEqual({});
  });
});

describe("R11C-7 '정식 이름' 칸은 머리말과 콜론이 있을 때만", () => {
  it('hasFormalLabel', () => {
    expect(hasFormalLabel('정식 이름 확인 필요')).toBe(false);
    expect(hasFormalLabel('정식이름은 담임이 확인')).toBe(false);
    expect(hasFormalLabel('정식 이름: 없음')).toBe(true);
    expect(hasFormalLabel('정식 이름 : MAPLE')).toBe(true);
    expect(hasFormalLabel('정식이름(여권)： MAPLE')).toBe(true);
    // 다음 줄의 콜론은 칸이 아님
    expect(hasFormalLabel('정식 이름 확인 필요\n상담: 있음')).toBe(false);
    expect(formalNoteIssue('정식 이름 확인 필요')).toBeUndefined();
  });
  it("올린 비고가 '정식 이름 확인 필요'면 지금 정식 이름을 이어받는다(지우지 않음)", () => {
    const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
    const CUR = [HEAD, ['10101', '1', '1', '1', '가상일', '', '', '', '정식 이름: MAPLE TESTNAME']];
    const list = readStudents([['학번', '이름', '비고'], ['10101', '가상일', '정식 이름 확인 필요']]).list;
    const c = planSenCarry(CUR, list, true);
    expect(c.formalCarried).toBe(1);
    const rows = rowsForSheet(HEAD, studentRecords(list, undefined, c.senOf, c.formalOf, c.nameOf)).rows;
    expect(rows[0][HEAD.indexOf('비고')]).toBe('정식 이름 확인 필요, 정식 이름: MAPLE TESTNAME');
    expect(formalCarryText(c)).not.toContain('정식 이름을 지웁니다');
  });
});

describe('R11U-16 새 학년도 정식 이름 이월 글: 어느 학번인지 늘 밝힘', () => {
  it("새 학년도면 이어받는 학생은 '새 학번', 이어받지 못한 학생은 '지난 학번'", () => {
    const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
    const CUR = [HEAD, ['10101', '1', '1', '1', '가상일', '', '', '', '정식 이름: MAPLE TESTNAME'], ['10102', '1', '1', '2', '나가상', '', '', '', '정식 이름: ZOE TESTNAME']];
    const list = readStudents([['학번', '학년', '반', '번호', '이름', '지난 학번'], ['20105', '2', '1', '5', '가상일', '10101']]).list;
    const t = formalCarryText(planSenCarry(CUR, list, false)) || '';
    expect(t).toContain('정식 이름이 없는 학생 1명(새 학번 20105)은');
    expect(t).toContain('1명(지난 학번 10102)은 새 명단에서');
    expect(t).not.toMatch(/\(학번 /);
  });
  it('같은 학년도면 그냥 학번', () => {
    const HEAD = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'];
    const CUR = [HEAD, ['10101', '1', '1', '1', '가상일', '', '', '', '정식 이름: MAPLE TESTNAME']];
    const t = formalCarryText(planSenCarry(CUR, readStudents([['학번', '이름'], ['10101', '가상일']]).list, true)) || '';
    expect(t).toContain('(학번 10101)');
  });
});

describe('R11C-8 한 낱말 짧은 영문 정식 이름은 확인을 묻는다', () => {
  const st = (num: number, name: string, formalName: string): IStudent => ({ grade: 1, cls: 1, num, name, formalName });
  const roster = [st(1, '가상일', 'ANNA'), st(2, '나가상', 'BATTESTBAYAR')];
  const res = (p: string): { reason: string; name?: string } => {
    const r = classifyPath(p, roster);
    return { reason: r.reason, name: r.student && (r.student as IStudent).name };
  };
  it("'Anna Karenina 독후감'은 name-weak(확인), 7글자 이상 한 낱말은 그대로 name", () => {
    expect(res('Anna Karenina 독후감.hwp')).toEqual({ reason: 'name-weak', name: '가상일' });
    expect(res('ANNA_보고서.hwp')).toEqual({ reason: 'name-weak', name: '가상일' });
    expect(res('Battestbayar 보고서.hwp')).toEqual({ reason: 'name', name: '나가상' });
    // 학번이 있으면 예전처럼 학번으로
    expect(res('10101 ANNA 보고서.hwp')).toEqual({ reason: 'id', name: '가상일' });
  });
});

describe('R11F-11 학생 명단 맞추기 꺼짐 안내 닫기', () => {
  const saved = { savedAt: '2026-12-15T10:00:00Z' };
  it('꺼져 있고 학적변동이 연결되어 있으면 보이고, 일부러 끈 채로 씀을 누른 그 저장이면 닫힘, 다시 저장하면 다시 보임', () => {
    expect(rosterOffNoteShown({ saved, on: false, enrollLinked: true })).toBe(true);
    expect(rosterOffNoteShown({ saved, on: false, enrollLinked: true, kept: { savedAt: saved.savedAt } })).toBe(false);
    expect(rosterOffNoteShown({ saved: { savedAt: '2026-12-16T10:00:00Z' }, on: false, enrollLinked: true, kept: { savedAt: saved.savedAt } })).toBe(true);
    expect(rosterOffNoteShown({ saved, on: true, enrollLinked: true })).toBe(false);
    expect(rosterOffNoteShown({ saved, on: false, enrollLinked: false })).toBe(false);
    expect(rosterOffNoteShown({ on: false, enrollLinked: true })).toBe(false);
    expect(ROSTER_OFF_NOTE).toContain(`'${ROSTER_OFF_KEEP_BUTTON}'`);
  });
});

describe('R11U-17 실행기 버전 글은 한 문장', () => {
  it("'실행 프로그램(v21)이 … v24보다 낮습니다'", () => {
    const saved = { runbookVersion: 21, savedAt: 'a' } as unknown as Parameters<typeof runnerDowngradeText>[0];
    const mark = { runbookVersion: 24, savedAt: 'a' } as unknown as Parameters<typeof runnerDowngradeText>[1];
    const t = runnerDowngradeText(saved, mark) || '';
    expect(t).toContain('실행기 설정의 실행 프로그램(v21)이 이 앱이 마지막으로 준비한 v24보다 낮습니다');
    expect(t).not.toContain('v21로,');
    const p = runnerDowngradeText({ runbookVersion: 24, savedAt: 'a' } as unknown as Parameters<typeof runnerDowngradeText>[0], mark, 21) || '';
    expect(p).toContain('Azure에 올라가 있는 실행 프로그램(v21)이 이 앱이 마지막으로 준비한 v24보다 낮습니다');
  });
});

describe('R11F-3·R11F-5·R11F-4·R11U-7·R10U-2 문서', () => {
  it("⓪은 '처음 올릴 때'가 아니라 2.4.1부터 필요한 확인이고, 흐름 SentAt·반복 확인은 그대로 남음", () => {
    expect(FLOW_FIRST_NOTE).not.toContain('처음 올릴 때');
    expect(FLOW_FIRST_NOTE).toContain('2.4.1부터 필요');
    expect(FLOW_FIRST_NOTE).toContain('2026-12-15');
    expect(FLOW_FIRST_NOTE).toContain('새로 만들거나 넘겨받았을 때');
    expect(FLOW_FIRST_NOTE).toContain('SentAt');
    expect(FLOW_FIRST_NOTE).toContain('0~23');
    expect(DEPLOY_ORDER).toContain(FLOW_FIRST_NOTE);
    expect(RUNNER_REPREPARE_NOTE).not.toContain('운영 2.4.0의 실행 프로그램은 v23');
    expect(RUNNER_REPREPARE_NOTE).toContain('실행기를 새로 만들었을 때');
    expect(RUNNER_REPREPARE_NOTE).toContain('자동 작업 다시 준비하기');
    expect(CHANGES_241_NOTE).toContain('2026-12-15 운영 반영');
  });
  it('인수인계 문서에 흐름 SentAt·실행기 다시 준비 확인 줄', () => {
    const facts = handoverFacts({ rootFolder: '보고서', dataFolder: 'D', appRootFolder: 'R' });
    const rec = facts.find((f) => f.label === '운영 배포 기록(확인 줄)')!;
    expect(rec.value).toContain('2.4.1 운영 반영: 2026-12-15');
    expect(rec.value).toContain('SentAt) 넣음: (넣은 날을 손으로 적기)');
    // 12회차 합치기: 2.4.1 때(v24) 줄은 남기고, 다음 버전 실행기 줄을 따로 둔다
    expect(rec.value).toContain('(v24, 2.4.1): (누른 날을 손으로 적기)');
    expect(rec.value).toContain(`실행기 v${GRAPH_RUNBOOK_VERSION} ‘자동 작업 다시 준비하기’(학생 명단 맞추기 켠 채): (누른 날을 손으로 적기)`);
    expect(rec.value).not.toContain('판');
  });
  it('2.4.0으로 되돌리면 상담 기록 저장 보호가 없다는 경고(R11F-5)', () => {
    expect(ROLLBACK_24_NOTE).toContain('④ 2.4.0에는 2.4.1에서 고친 상담 기록 저장 보호가 없습니다');
    expect(ROLLBACK_24_NOTE).toContain('2.4.1 아래로는 되도록 되돌리지 않고');
    const deploy = YEAR_STEPS.find((s) => s.id === 'deploy')!;
    expect(JSON.stringify(deploy)).toContain(JSON.stringify(ROLLBACK_24_NOTE).slice(1, -1));
  });
  it('README: ⓪·되돌리기 경고·2.4.1 설명이 실제 동작과 같음(R11F-4·R11U-7)', () => {
    const readme = readRoot('README.md');
    expect(readme).not.toContain('처음 올릴 때');
    expect(readme).toContain('2.4.1부터 필요');
    expect(readme).toContain('상담 기록 저장 보호가 없어');
    expect(readme).not.toContain('지난 날·쉬는 날을 가까운 날로');
    expect(readme).toContain('끝나는 날을 시작일로 맞춤');
    expect(readme).not.toContain('내 학급 상담');
    expect(readme).toContain('우리 반 상담 기록');
    expect(readme).not.toContain('운영 2.4.0의 v23');
    const yml = readRoot('.github/workflows/release.yml');
    expect(yml).not.toContain('처음 올릴 때');
  });
  it('처음 화면 도움말에 운영 주소를 박지 않음(테스트 앱 선생님을 운영으로 보내지 않게), 이름은 앱 웹 주소', () => {
    const all = JSON.stringify(GUIDES);
    expect(all).not.toContain('https://gpchoi91.github.io/report-sorter/');
    expect(all).toContain('앱 웹 주소(내려받기 안내 상자에 나오는 주소');
    const yc = readRoot('src/webparts/reportSorter/services/yearChecklist.ts');
    expect(yc).not.toMatch(/Teams 앱·웹 주소|Teams 앱이나 웹 주소/);
    const mail = readRoot('src/webparts/reportSorter/components/AdminMailRunner.tsx') + readRoot('src/webparts/reportSorter/components/MailRun.tsx');
    expect(mail).not.toContain('웹파트');
  });
});
