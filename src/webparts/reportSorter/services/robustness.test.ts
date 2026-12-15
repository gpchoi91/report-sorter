import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

// 테스트 환경(jsdom)에는 TextEncoder가 없다
const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 1.59 오류 점검: 여러 예외 상황(깨진 zip, 빈 파일, 긴 이름, 로그인 만료, 네트워크 끊김, 파일 잠김,
 * 다시 시도 중복, 설정 동시 저장 등)에서 앱이 멈추거나 데이터를 잃지 않는지 확인한다.
 */
import { classifyPath, findStudentRefs, sanitizeName, IStudent } from './classify';
import { Graph, GraphError, NETWORK_MSG, friendlyError, getAllPages, isStudentAccount, retryDelay } from './graph';
import { IPlanItem, appendLog, buildChatHtml, recordMissing, buildPlan, fitPath, runPlan, uploadOnce, withSuffix } from './processor';
import { chatSizeProblem } from './limits';
import { mergeChanged } from './store';
import { dateText, pickHeaderRow } from './excelSplit';
import { pickClassFolder } from './classFolder';
import { cancelNotSubmitted } from './activities';
import { expandZip, isJunk, loadJSZip } from './zip';

const roster: IStudent[] = [
  { grade: 1, cls: 4, num: 15, name: '윤사상' },
  { grade: 2, cls: 3, num: 2, name: '김하늘' },
  { grade: 2, cls: 3, num: 7, name: '이진' }
];

const ab = (s: string): ArrayBuffer => {
  const b = new TextEncoder().encode(s);
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
};
function fileOf(name: string, data: ArrayBuffer): File {
  return { name, size: data.byteLength, arrayBuffer: async () => data } as unknown as File;
}
async function zipOf(files: Record<string, string | ArrayBuffer>): Promise<ArrayBuffer> {
  const JSZip = await loadJSZip();
  const z = new JSZip();
  Object.keys(files).forEach((k) => z.file(k, files[k]));
  const u8 = await z.generateAsync({ type: 'uint8array' });
  return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength) as ArrayBuffer;
}

describe('파일 이름', () => {
  it('120자가 넘는 이름을 줄여도 확장자는 남는다', () => {
    const n = sanitizeName(`${'가'.repeat(130)}.hwp`);
    expect(n.length).toBeLessThanOrEqual(120);
    expect(n.endsWith('.hwp')).toBe(true);
  });
  it('쓸 수 없는 문자·제어 문자·앞뒤 점을 지운다', () => {
    expect(sanitizeName('..보고서:1/2?\u0007.hwp ')).toBe('보고서 1 2 .hwp');
  });
  it('경로가 너무 길면 파일 이름 본문만 줄인다', () => {
    const p = fitPath('a'.repeat(370), `${'나'.repeat(40)}.hwpx`);
    expect(p.length).toBeLessThanOrEqual(400);
    expect(p.endsWith('.hwpx')).toBe(true);
    expect(fitPath('짧은/폴더', '보고서.hwp')).toBe('짧은/폴더/보고서.hwp');
  });
});

describe('학생 찾기 경계', () => {
  it("'2학년 3반 2차 보고서'의 2는 학생 번호가 아니다", () => {
    expect(findStudentRefs('2학년 3반 2차 보고서.hwp')).toEqual([]);
    expect(findStudentRefs('1학년 4반 3조 발표.hwp')).toEqual([]);
    const c = classifyPath('2학년 3반 2차 보고서.hwp', roster);
    expect(c.reason).toBe('class');
    expect(c.cls).toBe(3);
  });
  it('번호 뒤에 띄어 쓴 성(장·조·주)은 이름이다', () => {
    expect(findStudentRefs('1학년 4반 15 장미영.hwp')).toEqual([{ grade: 1, cls: 4, num: 15 }]);
    expect(findStudentRefs('2학년 3반 7 조민수.hwp')).toEqual([{ grade: 2, cls: 3, num: 7 }]);
    expect(findStudentRefs('2학년3반7 주하.hwp')).toEqual([{ grade: 2, cls: 3, num: 7 }]);
  });
  it('번호 뒤에 이름이 붙는 보통 표기는 그대로 인식', () => {
    expect(findStudentRefs('2학년 3반 2번 김하늘.hwp')).toEqual([{ grade: 2, cls: 3, num: 2 }]);
    expect(findStudentRefs('2학년3반7 이진.hwp')).toEqual([{ grade: 2, cls: 3, num: 7 }]);
  });
  it('전각 숫자 학번', () => {
    expect(findStudentRefs('１０４１５ 윤사상.hwp')).toEqual([{ grade: 1, cls: 4, num: 15 }]);
  });
  it('학생 계정 모양 구별', () => {
    expect(isStudentAccount('26_10415@school.kr')).toBe(true);
    expect(isStudentAccount('teacher@school.kr')).toBe(false);
    expect(isStudentAccount(undefined)).toBe(false);
  });
});

describe('zip·빈 파일', () => {
  it('깨진 zip이 있어도 다른 파일은 그대로 계획에 들어가고, 안내가 남는다', async () => {
    const plan = await buildPlan(
      [fileOf('깨진.zip', ab('this is not a zip')), fileOf('10415 윤사상.hwp', ab('hwp'))],
      roster
    );
    expect(plan.items.map((i) => i.fileName).sort()).toEqual(['10415 윤사상.hwp', '깨진.zip']);
    expect((plan.warnings || []).join()).toMatch(/압축을 풀지 못했습니다/);
  });
  it('0바이트 파일은 빼고 알려 준다(zip 안의 빈 파일 포함)', async () => {
    const z = await zipOf({ '10415 윤사상.hwp': 'x', '20302 김하늘.hwp': '' });
    const plan = await buildPlan([fileOf('빈.hwp', new ArrayBuffer(0)), fileOf('묶음.zip', z)], roster);
    expect(plan.items.map((i) => i.fileName)).toEqual(['10415 윤사상.hwp']);
    expect((plan.warnings || []).length).toBe(2);
  });
  it('zip 안 zip(2단계)·윈도 경로·__MACOSX', async () => {
    const inner2 = await zipOf({ '20302 김하늘.hwp': 'a' });
    const inner1 = await zipOf({ '안쪽.zip': inner2, '__MACOSX/._x': 'm' });
    const outer = await zipOf({ '바깥.zip': inner1, '2학년\\10415 윤사상.hwp': 'b' });
    const files = await expandZip('전체.zip', outer);
    const names = files.map((f) => f.name).sort();
    expect(names).toEqual(['10415 윤사상.hwp', '20302 김하늘.hwp']);
    expect(files.find((f) => f.name === '10415 윤사상.hwp')!.path).toBe('2학년/10415 윤사상.hwp');
    expect(isJunk('a\\__MACOSX\\b')).toBe(true);
  });
  it('엑셀을 못 읽으면(.xls) 파일 그대로 두고 이유를 알려 준다', async () => {
    const plan = await buildPlan([fileOf('2학년 3반 명단.xls', ab('old excel'))], roster);
    expect(plan.items).toHaveLength(1);
    expect((plan.warnings || []).join()).toMatch(/\.xlsx로 저장/);
  });
});

describe('엑셀 칸', () => {
  it('머리글: 제목 한 칸 행은 건너뛰고, 칸이 하나뿐인 머리글도 찾는다', () => {
    expect(pickHeaderRow([['2학년 3반 독서 보고서'], ['학번', '이름', '내용'], ['20302', '김하늘', 'x']])).toBe(2);
    expect(pickHeaderRow([['이름'], ['2학년', '3반']])).toBe(1);
    expect(pickHeaderRow([['안내문'], ['자료']])).toBe(0);
  });
  it('시간만 적힌 칸', () => {
    expect(dateText(new Date(Date.UTC(1899, 11, 30, 9, 5)))).toBe('09:05');
  });
  it('날짜 칸은 2026-12-05 꼴로', () => {
    expect(dateText(new Date(Date.UTC(2026, 11, 5)))).toBe('2026-12-05');
    expect(dateText(new Date(Date.UTC(2026, 11, 5, 13, 30)))).toBe('2026-12-05 13:30');
  });
});

// ---------------------------------------------------------------- Graph 호출
type FakeRes = { status: number; body?: unknown; headers?: Record<string, string> };
function res(r: FakeRes): Response {
  const h = r.headers || {};
  return {
    ok: r.status >= 200 && r.status < 300,
    status: r.status,
    statusText: '',
    headers: { get: (k: string) => h[k] || (r.body !== undefined ? (k === 'Content-Type' ? 'application/json' : null) : null) },
    json: async () => r.body,
    arrayBuffer: async () => new ArrayBuffer(0)
  } as unknown as Response;
}

describe('Graph.call 다시 시도', () => {
  const realFetch = global.fetch;
  const realTimeout = global.setTimeout;
  beforeAll(() => {
    // 기다리는 시간 없이
    (global as unknown as { setTimeout: unknown }).setTimeout = (fn: () => void) => realTimeout(fn, 0);
  });
  afterAll(() => {
    global.fetch = realFetch;
    (global as unknown as { setTimeout: unknown }).setTimeout = realTimeout;
  });

  it('엑셀 세션(1.90.2): 그동안 그 파일 workbook 요청에 세션 머리글이 붙고, 겹치면 하나를 같이 쓰고, 끝나면 닫는다', async () => {
    const seen: { url: string; sid?: string }[] = [];
    global.fetch = jest.fn(async (u: unknown, init: RequestInit) => {
      const url = String(u);
      seen.push({ url, sid: (init.headers as Record<string, string>)['workbook-session-id'] });
      return res({ status: 200, body: /createSession$/.test(url) ? { id: 'S1' } : { v: 1 } });
    }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await Promise.all([
      g.withWorkbookSession('d', 'F1', async () => {
        await g.call('GET', '/drives/d/items/F1/workbook/worksheets/a/usedRange');
        await g.call('GET', '/drives/d/items/F2/workbook/worksheets/a/usedRange');
      }),
      g.withWorkbookSession('d', 'F1', () => g.call('PATCH', "/drives/d/items/F1/workbook/worksheets/a/range(address='A1')", { values: [[1]] }))
    ]);
    await g.call('GET', '/drives/d/items/F1/workbook/worksheets/a/usedRange');
    expect(seen.filter((x) => /createSession$/.test(x.url)).length).toBe(1);
    expect(seen.filter((x) => /closeSession$/.test(x.url)).map((x) => x.sid)).toEqual(['S1']);
    const ws = seen.filter((x) => /worksheets/.test(x.url));
    expect(ws.filter((x) => /F2/.test(x.url)).map((x) => x.sid)).toEqual([undefined]);
    expect(ws.filter((x) => /F1/.test(x.url)).map((x) => x.sid)).toEqual(['S1', 'S1', undefined]);
  });

  it('엑셀 세션을 못 열면 세션 없이 그대로 한다', async () => {
    global.fetch = jest.fn(async (u: unknown) =>
      /createSession$/.test(String(u)) ? res({ status: 403, body: { error: { message: 'denied' } } }) : res({ status: 200, body: { v: 1 } })
    ) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.withWorkbookSession('d', 'F1', () => g.call('GET', '/drives/d/items/F1/workbook/worksheets/a/usedRange'))).resolves.toEqual({ v: 1 });
  });

  it('엑셀 세션이 끊기면(404 세션 없음) 세션 없이 한 번 다시 보내고 그 뒤로는 세션 없이', async () => {
    const seen: (string | undefined)[] = [];
    global.fetch = jest.fn(async (u: unknown, init: RequestInit) => {
      const url = String(u);
      const sid = (init.headers as Record<string, string>)['workbook-session-id'];
      if (/createSession$/.test(url)) return res({ status: 201, body: { id: 'S1' } });
      if (/closeSession$/.test(url)) return res({ status: 204, body: {} });
      seen.push(sid);
      return sid ? res({ status: 404, body: { error: { code: 'InvalidSessionNotFound', message: 'session not found' } } }) : res({ status: 200, body: { v: 1 } });
    }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await g.withWorkbookSession('d', 'F1', async () => {
      await expect(g.call('PATCH', "/drives/d/items/F1/workbook/worksheets/a/range(address='A1')", { values: [[1]] })).resolves.toEqual({ v: 1 });
      await g.call('GET', '/drives/d/items/F1/workbook/worksheets/a/usedRange');
    });
    expect(seen).toEqual(['S1', undefined, undefined]);
  });

  it('엑셀 세션 안의 일반 404(없는 표 등)는 세션을 버리지 않는다', async () => {
    const seen: (string | undefined)[] = [];
    global.fetch = jest.fn(async (u: unknown, init: RequestInit) => {
      const url = String(u);
      const sid = (init.headers as Record<string, string>)['workbook-session-id'];
      if (/createSession$/.test(url)) return res({ status: 201, body: { id: 'S1' } });
      if (/closeSession$/.test(url)) return res({ status: 204, body: {} });
      seen.push(sid);
      return /tables/.test(url) ? res({ status: 404, body: { error: { code: 'ItemNotFound', message: 'not found' } } }) : res({ status: 200, body: { v: 1 } });
    }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await g.withWorkbookSession('d', 'F1', async () => {
      await expect(g.call('GET', '/drives/d/items/F1/workbook/tables/T1/columns')).rejects.toMatchObject({ status: 404 });
      await g.call('GET', '/drives/d/items/F1/workbook/worksheets/a/usedRange');
    });
    expect(seen).toEqual(['S1', 'S1']);
  });

  it('401이면 토큰을 새로 받아 한 번 다시 보낸다', async () => {
    const tokens: (boolean | undefined)[] = [];
    const g = new Graph({ getToken: async (_r, force) => { tokens.push(force); return force ? 'new' : 'old'; } });
    const seen: string[] = [];
    global.fetch = jest.fn(async (_u: unknown, init: RequestInit) => {
      const auth = (init.headers as Record<string, string>).Authorization;
      seen.push(auth);
      return res(auth === 'Bearer old' ? { status: 401, body: { error: { message: 'expired' } } } : { status: 200, body: { ok: 1 } });
    }) as unknown as typeof fetch;
    await expect(g.call('GET', '/me')).resolves.toEqual({ ok: 1 });
    expect(seen).toEqual(['Bearer old', 'Bearer new']);
  });

  it('네트워크가 끊겼다 이어지면 GET은 다시 보내 성공한다', async () => {
    let n = 0;
    global.fetch = jest.fn(async () => {
      if (n++ < 2) throw new TypeError('Failed to fetch');
      return res({ status: 200, body: { v: 1 } });
    }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.call('GET', '/me')).resolves.toEqual({ v: 1 });
    expect(n).toBe(3);
  });

  it('POST는 502를 받으면 다시 보내지 않는다(서버가 이미 처리했을 수 있음)', async () => {
    let n = 0;
    global.fetch = jest.fn(async () => { n++; return res({ status: 502, body: {} }); }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.call('POST', '/chats/x/messages', { a: 1 })).rejects.toMatchObject({ status: 502 });
    expect(n).toBe(1);
  });

  it('401이 계속되면 한 번만 다시 받고 오류로 끝난다', async () => {
    let n = 0;
    global.fetch = jest.fn(async () => { n++; return res({ status: 401, body: { error: { message: 'no' } } }); }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.call('GET', '/me')).rejects.toMatchObject({ status: 401 });
    expect(n).toBe(2);
  });

  it('POST는 네트워크 오류에 다시 보내지 않는다(채팅 두 번 가는 것 방지)', async () => {
    let n = 0;
    global.fetch = jest.fn(async () => {
      n++;
      throw new TypeError('Failed to fetch');
    }) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.call('POST', '/chats/x/messages', { a: 1 })).rejects.toMatchObject({ status: 0, message: NETWORK_MSG });
    expect(n).toBe(1);
  });

  it('파일 잠김(423)·과부하(429)는 기다렸다 다시', async () => {
    const codes = [423, 429, 200];
    global.fetch = jest.fn(async () => res({ status: codes.shift()!, body: {}, headers: { 'Retry-After': '1' } })) as unknown as typeof fetch;
    const g = new Graph({ getToken: async () => 't' });
    await expect(g.call('POST', '/drives/d/items/i/workbook/tables/t/rows/add', {})).resolves.toEqual({});
  });

  it('Retry-After는 120초까지 따르고(E-13), 머리글이 없으면 2^n초(30초까지)', () => {
    expect(retryDelay(0, '3600')).toBe(120000);
    expect(retryDelay(0, '45')).toBe(45000);
    expect(retryDelay(0, '3600', 60)).toBe(60000);
    expect(retryDelay(2)).toBe(4000);
    expect(retryDelay(9)).toBe(30000);
    expect(retryDelay(1, 'abc')).toBe(2000);
    // HTTP 날짜 꼴
    const at = new Date(Date.now() + 50000).toUTCString();
    const ms = retryDelay(0, at);
    expect(ms).toBeGreaterThanOrEqual(48000);
    expect(ms).toBeLessThanOrEqual(51000);
  });

  it('오류 문구를 선생님 말로', () => {
    expect(friendlyError(new GraphError(403, 'Access denied'))).toMatch(/권한이 없습니다/);
    expect(friendlyError(new GraphError(423, 'locked'))).toMatch(/잠겨/);
    expect(friendlyError(new TypeError('Failed to fetch'))).toBe(NETWORK_MSG);
  });
});

describe('여러 쪽 목록', () => {
  it('@odata.nextLink 끝까지 모은다', async () => {
    const pages: Record<string, unknown> = {
      '/a': { value: [1, 2], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/b' },
      'https://graph.microsoft.com/v1.0/b': { value: [3] }
    };
    const g = { call: async (_m: string, p: string) => pages[p] } as unknown as Graph;
    await expect(getAllPages<number>(g, '/a')).resolves.toEqual({ value: [1, 2, 3] });
  });
});

describe('다시 시도해도 중복 저장 안 함', () => {
  it('같은 이름·같은 내용이면 이미 있는 파일을 쓴다, 내용이 다르면 따로 보관', async () => {
    const calls: string[] = [];
    const g = {
      upload: async (_d: string, p: string, data: ArrayBuffer, c: string) => {
        calls.push(c);
        if (c === 'fail') throw new GraphError(409, 'nameAlreadyExists');
        return { id: 'n', name: '보고서 1.hwp', webUrl: 'u', size: data.byteLength };
      },
      getItemByPath: async () => ({ id: 'e', name: '보고서.hwp', webUrl: 'u', size: 3 }),
      downloadItem: async () => ab('abc')
    } as unknown as Graph;
    const same = await uploadOnce(g, 'd', 'a/보고서.hwp', ab('abc'));
    expect(same.existed).toBe(true);
    // 같은 양식이라 크기만 같은 다른 학생 파일은 덮지도, 버리지도 않고 따로 보관
    const lookalike = await uploadOnce(g, 'd', 'a/보고서.hwp', ab('xyz'));
    expect(lookalike.existed).toBe(false);
    const diff = await uploadOnce(g, 'd', 'a/보고서.hwp', ab('abcd'));
    expect(diff.existed).toBe(false);
    expect(diff.item.name).toBe('보고서 1.hwp');
    expect(calls).toEqual(['fail', 'fail', 'rename', 'fail', 'rename']);
  });
});

describe('설정 동시 저장', () => {
  it('내가 바꾼 칸만 최신 내용에 얹는다(다른 분이 바꾼 칸은 남는다)', () => {
    const start = { a: 1, b: { x: 1 }, c: 'keep' };
    const mine = { a: 2, b: { x: 1 }, c: 'keep' };
    const latest = { a: 1, b: { x: 9 }, c: 'keep', d: 'new' };
    expect(mergeChanged(mine, start, latest)).toEqual({ a: 2, b: { x: 9 }, c: 'keep', d: 'new' });
  });
  it('내가 지운 칸은 지운다', () => {
    expect(mergeChanged<Record<string, number>>({ a: 1 }, { a: 1, b: 2 }, { a: 1, b: 2, c: 3 })).toEqual({ a: 1, c: 3 });
  });
});

describe('담임이 바뀐 반 폴더', () => {
  const hr = { grade: 1, cls: 4, teacherName: '새담임' };
  it('지금 이름 폴더가 있으면 그것', () => {
    expect(pickClassFolder(['104(새담임)', '104(옛담임)'], hr)).toBe('104(새담임)');
  });
  it('없으면 같은 반 번호의 예전 폴더를 쓴다', () => {
    expect(pickClassFolder(['103(다른반)', '104(옛담임)'], hr)).toBe('104(옛담임)');
    expect(pickClassFolder(['1040(아님)'], hr)).toBe('104(새담임)');
    expect(pickClassFolder([], hr)).toBe('104(새담임)');
  });
});

describe('보고서 저장 흐름(runPlan)', () => {
  /** 가짜 드라이브: 경로 → 크기 */
  function fakeGraph(
    files: Record<string, number>,
    logRows: (string | number)[][],
    contents: Record<string, ArrayBuffer> = {}
  ): { g: Graph; files: Record<string, number>; added: (string | number)[][][]; patched: { index: number; values: (string | number)[] }[] } {
    const added: (string | number)[][][] = [];
    const patched: { index: number; values: (string | number)[] }[] = [];
    const g = {
      getItemByPath: async (_d: string, p: string) =>
        p.endsWith('참여기록.xlsx') ? { id: 'log', name: 'log', webUrl: 'u' } : files[p] !== undefined ? { id: p, name: p.split('/').pop(), webUrl: 'u', size: files[p] } : undefined,
      downloadItem: async (it: { id: string }) => {
        if (!contents[it.id]) throw new GraphError(404, 'none');
        return contents[it.id];
      },
      listChildren: async () => [],
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'folder' }),
      upload: async (_d: string, p: string, data: ArrayBuffer, c: string) => {
        if (c === 'fail' && files[p] !== undefined) throw new GraphError(409, 'exists');
        files[p] = data.byteLength;
        contents[p] = data;
        return { id: p, name: p.split('/').pop(), webUrl: 'u', size: data.byteLength };
      },
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'],
      addTableColumn: async () => undefined,
      call: async () => ({ value: logRows.map((r) => ({ values: [r] })) }),
      addTableRows: async (_d: string, _i: string, _t: string, rows: (string | number)[][]) => {
        added.push(rows);
      },
      setTableCell: async (_d: string, _i: string, _t: string, index: number) => {
        patched.push({ index, values: [] });
        return true;
      }
    } as unknown as Graph;
    return { g, files, added, patched };
  }
  const hr = [{ grade: 1, cls: 4, teacherName: '담임', teacherEmail: 't@x' }];
  const me = { id: 'me', displayName: '나', userPrincipalName: 'me@x' };
  const item = (id: string, name: string, data: string, num: number): IPlanItem => ({
    id,
    source: name,
    fileName: name,
    data: ab(data),
    grade: 1,
    cls: 4,
    students: [{ grade: 1, cls: 4, num, name: `학생${num}` }],
    reason: 'id' as const
  });

  it('아주 긴 같은 이름 파일 여럿도 멈추지 않고 학번을 남겨 저장한다', async () => {
    const f = fakeGraph({}, []);
    const long = `${'가'.repeat(150)}.hwp`;
    const items = [item('a', long, 'a', 1), item('b', long, 'b', 2), item('c', long, 'c', 2)];
    const root = 'R'.repeat(200);
    await runPlan(items, { graph: f.g, driveId: 'd', rootFolder: root, year: 2026, activity: '독서', homerooms: hr, me, onLog: () => undefined });
    const names = Object.keys(f.files);
    expect(names).toHaveLength(3);
    names.forEach((n) => expect(n.length).toBeLessThanOrEqual(380));
    expect(names.some((n) => n.endsWith('_10401.hwp'))).toBe(true);
    expect(names.some((n) => n.endsWith('_10402_2.hwp'))).toBe(true);
  });

  it('같은 이름의 두 학생 파일은 학번을 붙여 둘 다 저장하고, 다시 올려도 늘어나지 않는다', async () => {
    const f = fakeGraph({}, []);
    const items = [item('a', '보고서.hwp', 'aaa', 1), item('b', '보고서.hwp', 'bbbb', 2)];
    const o = { graph: f.g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '독서', homerooms: hr, me, onLog: () => undefined };
    const r1 = await runPlan(items, o);
    expect(Object.keys(f.files).sort()).toEqual(['R/2026학년도/104(담임)/독서/보고서_10401.hwp', 'R/2026학년도/104(담임)/독서/보고서_10402.hwp']);
    expect(r1[0].uploaded).toBe(2);
    // 다시 시도: 새 파일 없음
    const r2 = await runPlan(items, o);
    expect(Object.keys(f.files)).toHaveLength(2);
    expect(r2[0].uploaded).toBe(0);
    expect(r2[0].already).toBe(2);
  });

  it('파일은 저장됐는데 참여기록이 빠졌던 경우, 다시 올리면 빠진 줄만 채운다', async () => {
    const path = 'R/2026학년도/104(담임)/독서/10401.hwp';
    const f = fakeGraph({ [path]: 3 }, [['10402', '학생2', '독서', '', '', '10402.hwp']], { [path]: ab('aaa') });
    const items = [item('a', '10401.hwp', 'aaa', 1), item('b', '10402.hwp', 'bbbb', 2)];
    const r = await runPlan(items, { graph: f.g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '독서', homerooms: hr, me, onLog: () => undefined });
    // 10401은 이미 있던 파일(기록은 없었음) → 줄 추가, 10402는 새 파일이지만 줄이 이미 있음 → 추가 안 함
    expect(f.added).toHaveLength(1);
    expect(f.added[0].map((x) => x[0])).toEqual(['10401']);
    expect(r[0].logAdded).toBe(1);
  });

  it('활동 참여·보고서 미제출: 파일이 있는 학생은 빼고, 파일 없는 반도 기록하며 빈 활동 폴더는 만들지 않는다', async () => {
    const f = fakeGraph({}, []);
    const folders: string[] = [];
    const g = f.g as unknown as { ensureFolder: (d: string, p: string) => Promise<unknown> };
    const orig = g.ensureFolder;
    g.ensureFolder = async (d: string, p: string) => {
      folders.push(p);
      return orig(d, p);
    };
    const hr2 = [...hr, { grade: 1, cls: 5, teacherName: '담임5', teacherEmail: 't5@x' }];
    const items = [item('a', '10401.hwp', 'aaa', 1)];
    const r = await runPlan(items, {
      graph: f.g,
      driveId: 'd',
      rootFolder: 'R',
      year: 2026,
      activity: '독서',
      homerooms: hr2,
      me,
      onLog: () => undefined,
      missing: [
        { grade: 1, cls: 4, num: 1, name: '학생1' }, // 파일이 있으니 제출
        { grade: 1, cls: 4, num: 3, name: '학생3' },
        { grade: 1, cls: 5, num: 7, name: '학생7' }
      ]
    });
    const c4 = r.find((x) => x.cls === 4)!;
    const c5 = r.find((x) => x.cls === 5)!;
    expect(c4.missing).toEqual(['10403 학생3']);
    expect(c5.missing).toEqual(['10507 학생7']);
    expect(c5.uploaded).toBe(0);
    expect(c5.folderUrl).toBeUndefined();
    expect(folders).not.toContain('R/2026학년도/105(담임5)/독서');
    const rows = f.added.flat();
    const status = (id: string): string | number | undefined => rows.find((x) => x[0] === id)?.[10];
    expect(status('10401')).toBe('제출');
    expect(status('10403')).toBe('미제출(활동 참여)');
    expect(status('10507')).toBe('미제출(활동 참여)');
    expect(rows.filter((x) => x[0] === '10401')).toHaveLength(1);
    expect(c5.logAdded).toBe(1);
  });

  it('미제출 줄은 다시 올려도 두 번 들어가지 않는다', async () => {
    const f = fakeGraph({}, [['10403', '학생3', '독서', '', '', '', '', '', '', '', '미제출(활동 참여)']]);
    const r = await runPlan([], {
      graph: f.g,
      driveId: 'd',
      rootFolder: 'R',
      year: 2026,
      activity: '독서',
      homerooms: hr,
      me,
      onLog: () => undefined,
      missing: [{ grade: 1, cls: 4, num: 3, name: '학생3' }]
    });
    expect(f.added).toHaveLength(0);
    expect(r[0].logAdded).toBe(0);
  });
});

describe('참여기록 제출 상태 이어 쓰기(appendLog)', () => {
  const COLS10 = ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고'];
  const o = (g: Graph): Parameters<typeof appendLog>[0] & Parameters<typeof recordMissing>[0] => ({
    graph: g,
    driveId: 'd',
    rootFolder: 'R',
    year: 2026,
    activity: '독서',
    me: { id: 'me', displayName: '나', userPrincipalName: 'me@x' },
    onLog: () => undefined
  });
  type Patch = { index: number; col: number; value: string };
  function g2(existing: (string | number)[][], cols: string[]): { g: Graph; added: (string | number)[][][]; patched: Patch[]; colAdds: string[] } {
    const added: (string | number)[][][] = [];
    const patched: Patch[] = [];
    const colAdds: string[] = [];
    let c = cols.slice();
    const g = {
      getItemByPath: async () => ({ id: 'log', name: 'log', webUrl: 'u' }),
      listChildren: async () => [],
      tableColumns: async () => c.slice(),
      addTableColumn: async (_d: string, _i: string, _t: string, n: string) => {
        colAdds.push(n);
        c = [...c, n];
      },
      call: async () => ({ value: existing.map((r, index) => ({ index, values: [r] })) }),
      addTableRows: async (_d: string, _i: string, _t: string, rows: (string | number)[][]) => {
        added.push(rows);
      },
      setTableCell: async (_d: string, _i: string, _t: string, index: number, col: number, value: string, check: (v: (string | number)[]) => boolean) => {
        if (!check(existing[index])) return false;
        patched.push({ index, col, value });
        existing[index] = existing[index].slice();
        existing[index][col] = value;
        return true;
      }
    } as unknown as Graph;
    return { g, added, patched, colAdds };
  }
  const row = (id: string, file: string, st: string): (string | number)[] => [id, '학생', '독서', 't', '나', file, '', '', '', '', st];

  it('예전 10열 표: 제출 상태 열을 붙이고 열 이름에 맞춰 넣는다', async () => {
    const f = g2([['10401', '학생1', '독서', 't', '나', 'a.hwp', 'u', '', '', '']], COLS10);
    const r = await appendLog(o(f.g), 'R/2026학년도/104(담임)', '104', [row('10402', '', '미제출(활동 참여)')]);
    expect(f.colAdds).toEqual(['제출 상태']);
    expect(r.added).toHaveLength(1);
    expect(f.added[0][0][10]).toBe('미제출(활동 참여)');
  });
  it('같은 활동에 이미 제출 줄(예전 기록 = 빈 상태 포함)이 있는 학생은 미제출로 적지 않는다', async () => {
    const f = g2([['10401', '학생1', '독서', 't', '나', 'a.hwp', 'u', '', '', '']], COLS10);
    const r = await appendLog(o(f.g), 'p', '104', [row('10401', '', '미제출(활동 참여)')]);
    expect(r.added).toHaveLength(0);
    expect(r.alreadySubmitted).toEqual(['10401']);
    expect(f.added).toHaveLength(0);
  });
  it('미제출이던 학생의 보고서가 들어오면 예전 줄을 나중에 제출함으로 바꾼다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10403', '', '미제출(활동 참여)'), row('10404', '', '미제출(활동 참여)')], cols);
    const r = await appendLog(o(f.g), 'p', '104', [row('10403', 'b.hwp', '제출')]);
    expect(r.added).toHaveLength(1);
    expect(r.lateFixed).toBe(1);
    expect(f.patched).toEqual([{ index: 0, col: 10, value: '나중에 제출함(예전 미제출 기록)' }]);
  });
  it('지난번에 정리하지 못한 미제출 줄도(이미 제출 줄이 있음) 다음 저장 때 고친다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10403', '', '미제출(활동 참여)'), row('10403', 'b.hwp', '제출')], cols);
    const r = await appendLog(o(f.g), 'p', '104', [row('10409', 'c.hwp', '제출')]);
    expect(r.lateFixed).toBe(1);
    expect(f.patched[0].index).toBe(0);
  });
  it('담임이 취소한 미제출은 같은 명단으로 다시 저장해도 다시 적지 않는다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10405', '', '미제출 표시 취소')], cols);
    const r = await appendLog(o(f.g), 'p', '104', [row('10405', '', '미제출(활동 참여)')]);
    expect(r.added).toHaveLength(0);
    expect(r.canceled).toEqual(['10405']);
  });
  it('이미 미제출로 적힌 학생은 다시 넣지 않고 알려 준다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10407', '', '미제출(활동 참여)')], cols);
    const r = await appendLog(o(f.g), 'p', '104', [row('10407', '', '미제출(활동 참여)')]);
    expect(r.added).toHaveLength(0);
    expect(r.alreadyMarked).toEqual(['10407']);
  });
  it('그래도 미제출로 적기: 취소된 적이 있어도 적는다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10405', '', '미제출 표시 취소')], cols);
    const added = await recordMissing(o(f.g), { grade: 1, cls: 4, teacherName: '담임' }, [{ grade: 1, cls: 4, num: 5, name: '학생5' }]);
    expect(added).toEqual(['10405 학생5']);
    expect(f.added[0][0][10]).toBe('미제출(활동 참여)');
  });
  it('나중에 제출함 줄만 있는 학생도 제출로 세지 않고, 그 줄은 중복 검사에서 빠진다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10406', '', '나중에 제출함(예전 미제출 기록)')], cols);
    const r = await appendLog(o(f.g), 'p', '104', [row('10406', '', '미제출(활동 참여)')]);
    expect(r.added).toHaveLength(1);
  });
  it('담임 취소: 그 학생·활동의 미제출 칸만 바꾼다', async () => {
    const cols = [...COLS10, '제출 상태'];
    const f = g2([row('10401', 'a.hwp', '제출'), row('10402', '', '미제출(활동 참여)'), [...row('10402', '', '미제출(활동 참여)').slice(0, 2), '다른 활동', ...row('10402', '', '미제출(활동 참여)').slice(3)]], cols);
    const n = await cancelNotSubmitted(f.g, 'd', 'R', 2026, { grade: 1, cls: 4, teacherName: '담임' }, ['10402'], '독서');
    expect(n).toBe(1);
    expect(f.patched).toEqual([{ index: 1, col: 10, value: '미제출 표시 취소' }]);
    expect(await cancelNotSubmitted(f.g, 'd', 'R', 2026, { grade: 1, cls: 4, teacherName: '담임' }, ['10402'], '독서')).toBe(0);
  });
});

describe('표 칸 하나 고치기(setTableCell)', () => {
  function fake(address: string, values: (string | number)[]): { g: Graph; calls: { m: string; p: string; b?: unknown }[] } {
    const g = new Graph({ getToken: async () => 't' } as never);
    const calls: { m: string; p: string; b?: unknown }[] = [];
    (g as unknown as { call: (m: string, p: string, b?: unknown) => Promise<unknown> }).call = async (m: string, p: string, b?: unknown) => {
      calls.push({ m, p, b });
      return m === 'GET' ? { address, values: [values] } : {};
    };
    return { g, calls };
  }
  it('시트 이름·절대 주소·열 계산', async () => {
    const a = fake("'참여기록'!A5:K5", ['10401']);
    expect(await a.g.setTableCell('d', 'i', 'T', 3, 10, '취소', () => true)).toBe(true);
    expect(a.calls[1].p).toBe(`/drives/d/items/i/workbook/worksheets/${encodeURIComponent('참여기록')}/range(address='K5')`);
    expect(a.calls[1].b).toEqual({ values: [['취소']] });
    const b = fake("'It''s a b'!$Y$3:AH3", ['x']);
    await b.g.setTableCell('d', 'i', 'T', 0, 2, 'v', () => true);
    expect(b.calls[1].p).toBe(`/drives/d/items/i/workbook/worksheets/${encodeURIComponent("It's a b")}/range(address='AA3')`);
  });
  it('다시 읽은 줄이 다르면 쓰지 않는다', async () => {
    const a = fake('Sheet1!A2:K2', ['99999']);
    expect(await a.g.setTableCell('d', 'i', 'T', 0, 10, 'v', (v) => v[0] === '10401')).toBe(false);
    expect(a.calls).toHaveLength(1);
  });
});

describe('담임 알림의 미제출 줄', () => {
  it('보고서와 미제출이 함께 있으면 두 줄, 미제출만 있으면 참여 기록 안내', () => {
    const both = buildChatHtml({
      classLabel: '1학년 4반',
      uploader: '나',
      sections: [{ activity: '독서', fileCount: 1, students: ['10401 학생1'], missing: ['10403 학생3'] }]
    });
    expect(both).toMatch(/보고서가 1학년 4반에 제출되었습니다/);
    expect(both).toMatch(/보고서 미제출 1명<\/b>: 10403 학생3/);
    const only = buildChatHtml({
      classLabel: '1학년 5반',
      uploader: '나',
      sections: [{ activity: '독서', fileCount: 0, students: [], missing: ['10507 학생7'] }]
    });
    expect(only).toMatch(/활동 참여 기록입니다/);
    expect(only).not.toMatch(/학생을 확인하지 못함/);
    expect(only).toMatch(/10507 학생7/);
  });
});

describe('채팅 크기 검사', () => {
  it('긴 메시지·큰 그림·큰 파일·빈 파일을 보내기 전에 막는다', () => {
    expect(chatSizeProblem('가'.repeat(30000))).toMatch(/너무 깁니다/);
    // 한글은 한 글자 3바이트: 1만 자도 Teams 한도를 넘는다
    expect(chatSizeProblem('가'.repeat(10000))).toMatch(/너무 깁니다/);
    expect(chatSizeProblem('hi', [{ key: 'k', name: 'a', type: 'image/png', base64: 'x'.repeat(4 * 1024 * 1024) } as never])).toMatch(/그림/);
    expect(chatSizeProblem('hi', [], [{ name: '큰.mp4', size: 300 * 1024 * 1024 }])).toMatch(/너무 커서/);
    expect(chatSizeProblem('hi', [], [{ name: '빈.txt', size: 0 }])).toMatch(/빈 파일/);
    expect(chatSizeProblem('안녕하세요', [], [{ name: 'a.hwp', size: 100 }])).toBeUndefined();
  });
  it('이름 뒤에 붙이기', () => {
    expect(withSuffix('보고서.hwp', '10415')).toBe('보고서_10415.hwp');
    expect(withSuffix('README', '2')).toBe('README_2');
  });
  it('지난 학년도에는 같은 반 번호의 다른 폴더로 이어 쓰지 않는다', () => {
    expect(pickClassFolder(['104(옛담임)'], { grade: 1, cls: 4, teacherName: '새담임' }, false)).toBe('104(새담임)');
  });
});
