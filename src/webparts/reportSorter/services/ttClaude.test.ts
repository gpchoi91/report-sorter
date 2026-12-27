jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { IClaudeFail, IClaudeModel } from './claudeEngine';
import { Graph, GraphError } from './graph';
import { TtAiError, askTt } from './ttAi';
import { ClaudeStore, claudeError, cleanKey, effortOf, hideKey, keyTail, modelName, modelOf, pickModels } from './ttClaude';
import { emptyDraft } from './ttMake';

Object.assign(globalThis, { TextEncoder: TE, TextDecoder: TD });

/** 시간표 짜기의 클로드. 키는 모두 지어낸 것 */
const KEY = 'sk-ant-api03-made-up-key-1234';
const m = (id: string, line: string, efforts: string[] = ['low', 'medium', 'high']): IClaudeModel => ({ id, name: `Claude ${line[0].toUpperCase()}${line.slice(1)} ${id}`, line, efforts });
const LIST = [m('9', 'opus'), m('8', 'sonnet'), m('7', 'opus'), m('6', 'haiku', []), m('5', 'other')];

function fake(): { g: Graph; calls: string[]; files: { [path: string]: string } } {
  const files: { [path: string]: string } = {};
  const calls: string[] = [];
  let n = 0;
  const g = new Graph({ getToken: async () => 'x' });
  (g as unknown as { call: unknown }).call = async (method: string, u: string, body?: ArrayBuffer): Promise<unknown> => {
    calls.push(`${method} ${decodeURIComponent(u)}`);
    if (u.indexOf('/me/drive?') === 0) return { id: 'D' };
    const path = /root:([^:?]+)/.exec(decodeURIComponent(u));
    const at = path ? path[1] : Object.keys(files)[0];
    if (/\/versions/.test(u)) return method === 'GET' ? { value: [{ id: '2.0' }, { id: '1.0' }] } : undefined;
    if (method === 'GET') {
      if (files[at] === undefined) throw new GraphError(404, '없음', 'itemNotFound');
      return /\/content/.test(u) ? Uint8Array.from(new TextEncoder().encode(files[at])).buffer : { id: 'I', eTag: `"${n}"`, name: at.split('/').pop() };
    }
    files[at] = new TextDecoder().decode(new Uint8Array(body!));
    return { id: 'I', eTag: `"${++n}"` };
  };
  return { g, calls, files };
}

describe('클로드 설정 저장', () => {
  it('본인 원드라이브의 따로 둔 파일에만 두고, 지우면 지난 판도 지우려 한다', async () => {
    const f = fake();
    const s = new ClaudeStore(f.g);
    expect(await s.load()).toEqual({ v: 1, by: 'copilot' });
    await s.save({ by: 'claude', key: KEY, model: '9', effort: 'high' });
    expect(Object.keys(f.files)).toEqual(['/앱 자료/대진고 편의 기능/시간표 짜기 클로드 설정.json']);
    expect(f.calls.every((c) => c.indexOf('GET /me/drive?') === 0 || c.indexOf(' /drives/D/') > 0)).toBe(true);
    expect(await s.load()).toEqual({ v: 1, by: 'claude', key: KEY, model: '9', effort: 'high' });
    expect(f.calls.some((c) => /versions/.test(c))).toBe(false);
    await s.save({ by: 'copilot', key: undefined });
    expect(f.files[Object.keys(f.files)[0]]).not.toContain('sk-ant');
    expect(f.calls.some((c) => /versions/.test(c))).toBe(true);
    expect(await s.load()).toEqual({ v: 1, by: 'copilot', model: '9', effort: 'high' });
  });
  it('키 모양이 아니면 받지 않고, 화면과 오류 글에서는 가린다', () => {
    expect([cleanKey(` "${KEY}"\n`), cleanKey('mypassword1234'), cleanKey('sk-1234567890123'), cleanKey('')]).toEqual([KEY, undefined, undefined, undefined]);
    expect(keyTail(KEY)).toBe('••••1234');
    expect(hideKey(`bad key ${KEY}.`)).toBe('bad key sk-ant-(가림).');
    expect(claudeError({ claude: true, status: 500, message: `x ${KEY}` }).raw).not.toContain('made-up');
  });
});

describe('클로드 모델과 노력', () => {
  it('갈래마다 새 모델 하나씩 보여 주고, 고른 갈래의 새 모델이 나오면 그것을 쓴다', () => {
    expect(pickModels(LIST).map((x) => x.id)).toEqual(['9', '8', '6']);
    expect(pickModels(LIST, '7').map((x) => x.id)).toEqual(['9', '8', '6']);
    expect(pickModels(LIST, '5').map((x) => x.id)).toEqual(['9', '8', '6', '5']);
    expect([modelOf(LIST, '7', 'opus')!.id, modelOf(LIST, '3', 'sonnet')!.id, modelOf(LIST, '8', 'fable')!.id]).toEqual(['9', '8', '8']);
    expect([modelOf(LIST)!.id, modelOf(LIST, '8')!.id, modelOf(LIST, '없음')!.id, modelOf([])]).toEqual(['9', '8', '9', undefined]);
    expect(modelName(m('5.6', 'sonnet'))).toBe('소넷 5.6');
  });
  it('모델에 없는 노력은 고르지 않는다', () => {
    expect([effortOf(LIST[0]), effortOf(LIST[0], 'high'), effortOf(LIST[0], 'max'), effortOf(m('1', 'opus', ['medium', 'max']), 'low'), effortOf(m('1', 'opus', ['low', 'max']), 'high'), effortOf(LIST[3], 'high'), effortOf(undefined)]).toEqual(['medium', 'high', 'high', 'medium', 'low', undefined, undefined]);
  });
});

describe('클로드가 안 될 때', () => {
  const kind = (x: Partial<IClaudeFail>): string => claudeError({ claude: true, message: '', ...x }).kind;
  it('까닭마다 짧은 한 줄로', () => {
    expect([kind({ status: 401, message: 'invalid x-api-key' }), kind({ status: 401, message: 'CORS requests are not allowed for this Organization' }), kind({ status: 400, message: 'Your credit balance is too low' }), kind({ status: 402 }), kind({ status: 429 }), kind({ status: 529 }), kind({ status: 404 }), kind({ status: 403 }), kind({ status: 413 }), kind({ status: 504 }), kind({ status: 400 })]).toEqual(['key', 'blocked', 'credit', 'credit', 'busy', 'busy', 'model', 'denied', 'long', 'slow', 'other']);
    expect((['network', 'timeout', 'refusal', 'cut'] as const).map((why) => kind({ why }))).toEqual(['offline', 'slow', 'refused', 'long']);
    expect(claudeError({ claude: true, status: 529, message: 'Overloaded' }).message).toBe('지금 클로드가 바쁩니다. 1~2분 뒤 다시 눌러 주세요.');
    expect(new TtAiError('busy').message).toContain('코파일럿');
  });
  it('거절하거나 모양이 다르게 답해도 요금이 드는 물음을 많이 되풀이하지 않는다', async () => {
    const rows = Array.from({ length: 20 }, (_, i) => ({ n: i + 1, cells: [{ c: 0, text: `가온${i}` }, { c: 1, text: '3' }] }));
    const run = async (ask: () => Promise<string>, by: 'claude' | 'copilot'): Promise<[number, string]> => {
      let n = 0;
      const e = await askTt({ by, ask: () => (n++, ask()), draft: emptyDraft(), sheets: [{ file: 'a', part: '', rows }], wish: '' }).catch((x) => x);
      return [n, (e as TtAiError).kind];
    };
    expect(await run(async () => Promise.reject(new TtAiError('refused')), 'claude')).toEqual([1, 'refused']);
    expect(await run(async () => '안녕하세요', 'claude')).toEqual([3, 'unread']);
    expect(await run(async () => '안녕하세요', 'copilot')).toEqual([7, 'unread']);
  });
});
