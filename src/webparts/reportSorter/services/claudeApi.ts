import type { IClaudeAsk, IClaudeEngine, IClaudeFail, IClaudeModel } from './claudeEngine';

/**
 * 클로드에 직접 묻기(웹 버전에만, 클로드를 고를 때만 받음). 선생님 본인의 API 키로 본인 브라우저에서 바로 부른다.
 * 키는 부르는 쪽이 넘겨 줄 때만 쓰고 여기 남기지 않는다. 학교 서버를 거치지 않는다.
 * 쓰는 것이 둘(모델 목록, 묻기)뿐이라 새 꾸러미를 더하지 않고 공식 문서의 HTTP 모양대로 부른다.
 */
const HOST = 'https://api.anthropic.com/v1/';
const LEVELS = ['low', 'medium', 'high', 'xhigh', 'max'];
/** 답 하나의 길이(생각하는 양까지). 자료를 나눠 묻는 데 넉넉하다 */
const MAX = 32000;
/** 이만큼 아무 소식이 없으면 멈춘다(생각하는 동안에도 서버가 가끔 신호를 보낸다) */
const QUIET_MS = 3 * 60 * 1000;
/** 모델 목록은 금방 온다. 막힌 인터넷에서 오래 기다리지 않게 */
const LIST_MS = 15 * 1000;
/** 서버가 알려 준 만큼 기다리는 것도 여기까지만 */
const WAIT_MAX = 30 * 1000;
/** 바쁘거나 끊겼을 때 다시 해 보는 사이. 답이 오기 시작한 뒤에는 다시 묻지 않는다(요금이 두 번 나오지 않게) */
const AGAIN_MS = [600, 1500];

interface IError {
  type?: string;
  message?: string;
  details?: { error_code?: string };
}
class Fail extends Error implements IClaudeFail {
  public claude: true = true;
  public status?: number;
  public type?: string;
  public code?: string;
  /** 서버가 다시 묻지 말라고 함 */
  public final?: boolean;
  /** 서버가 이만큼 쉬었다 물으라고 함 */
  public wait?: number;
  public sent?: number;
  public got?: number;
  constructor(message: string, public why?: IClaudeFail['why']) {
    super(message);
    Object.setPrototypeOf(this, Fail.prototype);
  }
}
const failed = (x: IError | undefined, status?: number): Fail => Object.assign(new Fail((x && x.message) || ''), { status, type: x && x.type, code: x && x.details && x.details.error_code });
const parse = (t: string): { error?: IError } & Record<string, unknown> => {
  try {
    return JSON.parse(t) || {};
  } catch {
    return {};
  }
};
const sleep = (ms: number, signal?: AbortSignal): Promise<void> =>
  new Promise((resolve) => {
    const t = setTimeout(resolve, ms);
    if (signal)
      signal.addEventListener('abort', () => {
        clearTimeout(t);
        resolve();
      });
  });

/** 한 번 부르기. read가 끝날 때까지 조용하면 끊는다(alive를 부르면 다시 센다) */
async function once<T>(key: string, path: string, body: object | undefined, signal: AbortSignal | undefined, quiet: number, read: (r: Response, alive: () => void) => Promise<T>): Promise<T> {
  const cut = new AbortController();
  let slow = false;
  let timer: ReturnType<typeof setTimeout> | undefined;
  const alive = (): void => {
    if (timer) clearTimeout(timer);
    timer = setTimeout(() => {
      slow = true;
      cut.abort();
    }, quiet);
  };
  const stop = (): void => cut.abort();
  if (signal) signal.addEventListener('abort', stop);
  if (signal && signal.aborted) cut.abort();
  alive();
  try {
    const r = await fetch(HOST + path, {
      method: body ? 'POST' : 'GET',
      headers: { 'content-type': 'application/json', 'x-api-key': key, 'anthropic-version': '2026-10-21', 'anthropic-dangerous-direct-browser-access': 'true' },
      ...(body ? { body: JSON.stringify(body) } : {}),
      // 쿠키나 앱 주소는 보내지 않는다
      credentials: 'omit',
      referrerPolicy: 'no-referrer',
      cache: 'no-store',
      signal: cut.signal
    });
    if (!r.ok) {
      const head = (n: string): string => (r.headers && r.headers.get(n)) || '';
      const t = await r.text().catch(() => '');
      const e = parse(t).error;
      throw Object.assign(failed(e || { message: t.slice(0, 200) }, r.status), { final: head('x-should-retry') === 'false', wait: Number(head('retry-after')) * 1000 || undefined });
    }
    return await read(r, alive);
  } catch (e) {
    if (e instanceof Fail) throw e;
    const why = signal && signal.aborted ? 'stopped' : slow ? 'timeout' : 'network';
    throw new Fail(String((e as Error)?.message || e || ''), why);
  } finally {
    if (timer) clearTimeout(timer);
    if (signal) signal.removeEventListener('abort', stop);
  }
}
/** 바쁨·서버 오류·연결 끊김은 조금 쉬었다 두 번까지 다시. begun = 답이 오기 시작함 */
async function call<T>(key: string, path: string, body: object | undefined, signal: AbortSignal | undefined, quiet: number, read: (r: Response, alive: () => void) => Promise<T>): Promise<T> {
  let begun = false;
  for (let i = 0; ; i++)
    try {
      return await once(key, path, body, signal, quiet, (r, alive) => {
        begun = true;
        return read(r, alive);
      });
    } catch (e) {
      const x = e as Fail;
      const again = x.why === 'network' || (!!x.status && (x.status === 408 || x.status === 409 || x.status === 429 || x.status >= 500));
      if (begun || !again || x.final || i >= AGAIN_MS.length || (x.wait || 0) > WAIT_MAX) throw e;
      await sleep(Math.max(x.wait || 0, AGAIN_MS[i] * (0.75 + Math.random() / 2)), signal);
      if (signal && signal.aborted) throw new Fail('', 'stopped');
    }
}

interface IUsage {
  input_tokens?: number;
  output_tokens?: number;
  cache_creation_input_tokens?: number;
  cache_read_input_tokens?: number;
}
interface IEvent {
  type?: string;
  message?: { usage?: IUsage };
  content_block?: { type?: string; text?: string };
  delta?: { type?: string; text?: string; stop_reason?: string; stop_details?: { category?: string } };
  usage?: IUsage;
  error?: IError;
}
interface IStream {
  text: string;
  stop?: string;
  why?: string;
  usage: IUsage;
  done: boolean;
}
/** 흘려 보내는 답(SSE)을 끝까지 모은다 */
async function readStream(r: Response, alive: () => void, out: IStream): Promise<IStream> {
  const take = (line: string): void => {
    if (line.indexOf('data:') !== 0) return;
    const e = parse(line.slice(5)) as IEvent;
    if (e.type === 'error') throw failed(e.error);
    if (e.type === 'message_start') out.usage = { ...(e.message && e.message.usage) };
    else if (e.type === 'content_block_start' && e.content_block && e.content_block.type === 'text') out.text += e.content_block.text || '';
    else if (e.type === 'content_block_delta' && e.delta && e.delta.type === 'text_delta') out.text += e.delta.text || '';
    else if (e.type === 'message_delta') {
      if (e.delta && e.delta.stop_reason) out.stop = e.delta.stop_reason;
      if (e.delta && e.delta.stop_details) out.why = e.delta.stop_details.category;
      out.usage = { ...out.usage, ...e.usage };
    } else if (e.type === 'message_stop') out.done = true;
  };
  const body = r.body!.getReader();
  const de = new TextDecoder();
  let rest = '';
  for (;;) {
    const { done, value } = await body.read();
    alive();
    rest += done ? de.decode() : de.decode(value, { stream: true });
    const lines = rest.split(/\r?\n/);
    rest = done ? '' : lines.pop() || '';
    lines.forEach(take);
    if (done) return out;
  }
}

interface IModelRow {
  id: string;
  display_name?: string;
  line?: string;
  max_tokens?: number;
  capabilities?: { effort?: { supported?: boolean } & { [level: string]: unknown } };
}
export const engine: IClaudeEngine = {
  models: (key, signal) =>
    call(key, 'models?limit=100', undefined, signal, LIST_MS, async (r) => {
      const l = (parse(await r.text()).data || []) as IModelRow[];
      return l.map((m): IClaudeModel => {
        const eff = m.capabilities && m.capabilities.effort;
        return {
          id: m.id,
          name: m.display_name || m.id,
          efforts: eff && eff.supported ? LEVELS.filter((x) => !!eff[x] && (eff[x] as { supported?: boolean }).supported === true) : [],
          ...(m.line ? { line: m.line } : {}),
          ...(m.max_tokens ? { max: m.max_tokens } : {})
        };
      });
    }),
  ask: async (o: IClaudeAsk) => {
    const body = { model: o.model, max_tokens: Math.min(MAX, o.max || MAX), stream: true, messages: [{ role: 'user', content: o.text }], ...(o.effort ? { output_config: { effort: o.effort } } : {}) };
    const r: IStream = { text: '', usage: {}, done: false };
    const used = (): { sent: number; got: number } => ({ sent: (r.usage.input_tokens || 0) + (r.usage.cache_creation_input_tokens || 0) + (r.usage.cache_read_input_tokens || 0), got: r.usage.output_tokens || 0 });
    try {
      await call(o.key, 'messages', body, o.signal, QUIET_MS, (x, alive) => readStream(x, alive, r));
      if (r.stop === 'refusal') throw new Fail(`refusal ${r.why || ''}`.trim(), 'refusal');
      // 길어서 끊겼어도 온 데까지는 돌려준다(부르는 쪽이 '끝'이 없는 것을 보고 나눠 다시 묻는다)
      if (!r.text.trim() && r.stop === 'max_tokens') throw new Fail('max_tokens', 'cut');
      if (!r.text.trim() && !r.done) throw new Fail('stream ended early', 'network');
    } catch (e) {
      // 안 됐어도 쓴 양은 알려 준다
      throw Object.assign(e as Fail, used());
    }
    return { text: r.text, ...used() };
  }
};
