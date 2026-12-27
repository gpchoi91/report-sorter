import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { engine } from './claudeApi';
import { claudeError } from './ttClaude';

Object.assign(globalThis, { TextEncoder: TE, TextDecoder: TD });

/** 클로드에 바로 묻기. 서버와 키는 모두 흉내 */
const KEY = 'sk-ant-api03-made-up-key-1234';
type Init = { method: string; headers: { [k: string]: string }; body?: string; signal: AbortSignal; credentials: string };
const calls: { url: string; init: Init }[] = [];
const real = globalThis.fetch;
/** 답을 조각조각 흘려 보낸다(글자 중간에서도 끊김) */
const stream = (events: object[], size: number = 7): object => {
  const all = new TextEncoder().encode(events.map((e) => `event: x\ndata: ${JSON.stringify(e)}\n\n`).join(''));
  let at = 0;
  return { ok: true, status: 200, body: { getReader: () => ({ read: async () => (at >= all.length ? { done: true } : { done: false, value: all.slice(at, (at += size)) }) }) } };
};
const bad = (status: number, type: string, message: string = 'x', details?: object): object => ({ ok: false, status, text: async () => JSON.stringify({ type: 'error', error: { type, message, details } }) });
const say = (text: string, stop: string = 'end_turn'): object[] => [
  { type: 'message_start', message: { usage: { input_tokens: 100, cache_read_input_tokens: 20, output_tokens: 1 } } },
  { type: 'content_block_start', index: 0, content_block: { type: 'thinking', thinking: '' } },
  { type: 'ping' },
  { type: 'content_block_delta', index: 0, delta: { type: 'thinking_delta', thinking: '속으로' } },
  { type: 'content_block_start', index: 1, content_block: { type: 'text', text: '' } },
  ...text.split('\n').map((t, i) => ({ type: 'content_block_delta', index: 1, delta: { type: 'text_delta', text: `${i ? '\n' : ''}${t}` } })),
  { type: 'message_delta', delta: { stop_reason: stop }, usage: { output_tokens: 55 } },
  { type: 'message_stop' }
];
const serve = (...l: (object | Error)[]): void => {
  calls.length = 0;
  let i = 0;
  globalThis.fetch = (async (url: string, init: Init) => {
    calls.push({ url, init });
    const x = l[Math.min(i++, l.length - 1)];
    if (x instanceof Error) throw x;
    return x;
  }) as unknown as typeof fetch;
};
const ask = (more: object = {}): Promise<{ text: string; sent: number; got: number }> => engine.ask({ key: KEY, model: 'm', text: '물음', ...more });
const kind = (p: Promise<unknown>): Promise<string> => p.then(() => 'ok', (e) => claudeError(e).kind);
afterAll(() => {
  globalThis.fetch = real;
});

describe('클로드에 바로 묻기', () => {
  it('생각은 빼고 글만, 조각난 한글도 그대로 모으고 쓴 양을 알려 준다', async () => {
    serve(stream(say('시수|가온누리|1|국어\n끝')));
    expect(await ask({ effort: 'high', max: 9000 })).toEqual({ text: '시수|가온누리|1|국어\n끝', sent: 120, got: 55 });
    const c = calls[0];
    expect([calls.length, c.url, c.init.method, c.init.credentials]).toEqual([1, 'https://api.anthropic.com/v1/messages', 'POST', 'omit']);
    expect(c.init.headers).toMatchObject({ 'x-api-key': KEY, 'anthropic-dangerous-direct-browser-access': 'true' });
    expect(JSON.parse(c.init.body!)).toEqual({ model: 'm', max_tokens: 9000, stream: true, messages: [{ role: 'user', content: '물음' }], output_config: { effort: 'high' } });
    expect(c.init.body).not.toContain('sk-ant');
  });
  it('모델 목록에서 되는 노력만 읽는다', async () => {
    const effort = { supported: true, low: { supported: true }, medium: { supported: true }, xhigh: { supported: false } };
    serve({ ok: true, status: 200, text: async () => JSON.stringify({ data: [{ id: 'a', display_name: 'Claude A', line: 'opus', max_tokens: 5, capabilities: { effort } }, { id: 'b', display_name: 'B', capabilities: { effort: { supported: false } } }] }) });
    expect(await engine.models(KEY)).toEqual([{ id: 'a', name: 'Claude A', line: 'opus', max: 5, efforts: ['low', 'medium'] }, { id: 'b', name: 'B', efforts: [] }]);
  });
  it('바쁘거나 끊기면 두 번까지 다시 하고, 키가 틀리면 바로 멈춘다', async () => {
    serve(bad(529, 'overloaded_error'), new TypeError('Failed to fetch'), stream(say('끝')));
    expect([(await ask()).text, calls.length]).toEqual(['끝', 3]);
    serve(bad(529, 'overloaded_error'));
    expect([await kind(ask()), calls.length]).toEqual(['busy', 3]);
    serve(new TypeError('Failed to fetch'));
    expect([await kind(ask()), calls.length]).toEqual(['offline', 3]);
    serve(bad(401, 'authentication_error', 'invalid x-api-key'));
    expect([await kind(engine.models(KEY)), calls.length]).toEqual(['key', 1]);
    serve(bad(400, 'billing_error', 'x', { error_code: 'enforced_spend_limit_reached' }));
    expect([await kind(ask()), calls.length]).toEqual(['credit', 1]);
  }, 20000);
  it('답이 오던 중의 오류, 거절, 끊김은 다시 묻지 않는다', async () => {
    serve(stream([...say('반').slice(0, 6), { type: 'error', error: { type: 'overloaded_error', message: 'Overloaded' } }]));
    expect([await kind(ask()), calls.length]).toEqual(['busy', 1]);
    serve(stream(say('', 'refusal')));
    expect([await kind(ask()), calls.length]).toEqual(['refused', 1]);
    serve(stream(say('', 'max_tokens')));
    expect(await kind(ask())).toBe('long');
    // 안 됐어도 쓴 양은 알려 준다
    serve(stream(say('', 'max_tokens')));
    expect(await ask().catch((e) => [e.sent, e.got])).toEqual([120, 55]);
    serve({ ok: false, status: 429, headers: { get: (n: string) => (n === 'retry-after' ? '40' : null) }, text: async () => '{}' });
    expect([await kind(ask()), calls.length]).toEqual(['busy', 1]);
    serve(bad(400, 'invalid_request_error', 'You have reached your specified API usage limits. You will regain access on 2027-01-01.'));
    expect([await kind(ask()), calls.length]).toEqual(['credit', 1]);
    serve(stream(say('시수|가', 'max_tokens')));
    expect((await ask()).text).toBe('시수|가');
    serve(stream(say('').slice(0, 3)));
    expect([await kind(ask()), calls.length]).toEqual(['offline', 1]);
  });
  it('그만두면 바로 끊고 다시 묻지 않는다', async () => {
    const c = new AbortController();
    calls.length = 0;
    globalThis.fetch = ((url: string, init: Init) => {
      calls.push({ url, init });
      return new Promise((_resolve, reject) => init.signal.addEventListener('abort', () => reject(new Error('aborted'))));
    }) as unknown as typeof fetch;
    const p = ask({ signal: c.signal }).catch((e) => e.why);
    c.abort();
    expect([await p, calls.length]).toEqual(['stopped', 1]);
  });
});
