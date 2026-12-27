import Anthropic, { APIConnectionError, APIConnectionTimeoutError, APIError, APIUserAbortError } from '@anthropic-ai/sdk';
import type { IClaudeAsk, IClaudeEngine, IClaudeFail, IClaudeModel } from '../src/webparts/reportSorter/services/claudeEngine';

/**
 * 클로드에 직접 묻기(웹 버전에만, 클로드를 고를 때만 받음). 선생님 본인의 API 키로 본인 브라우저에서 바로 부른다.
 * 키는 부르는 쪽이 넘겨 줄 때만 쓰고 여기 남기지 않는다. 학교 서버를 거치지 않는다.
 */
const LEVELS = ['low', 'medium', 'high', 'xhigh', 'max'] as const;
type Level = (typeof LEVELS)[number];
/** 답 하나의 길이(생각하는 양까지). 자료를 나눠 묻는 데 넉넉하다 */
const MAX = 32000;

const client = (key: string): Anthropic =>
  new Anthropic({ apiKey: key, authToken: null, baseURL: 'https://api.anthropic.com', dangerouslyAllowBrowser: true, maxRetries: 2, timeout: 5 * 60 * 1000, logLevel: 'off' });

function fail(e: unknown): IClaudeFail {
  if (e && (e as IClaudeFail).claude) return e as IClaudeFail;
  const message = String((e as Error)?.message || e || '');
  if (e instanceof APIUserAbortError) return { claude: true, message, why: 'stopped' };
  if (e instanceof APIConnectionTimeoutError) return { claude: true, message, why: 'timeout' };
  if (e instanceof APIConnectionError) return { claude: true, message, why: 'network' };
  if (e instanceof APIError) {
    const body = (e.error || {}) as { error?: { type?: string; message?: string; details?: { error_code?: string } } };
    return { claude: true, status: e.status, type: body.error?.type || e.type || undefined, code: body.error?.details?.error_code, message: body.error?.message || message };
  }
  return { claude: true, message };
}

export const engine: IClaudeEngine = {
  models: async (key) => {
    try {
      const out: IClaudeModel[] = [];
      for await (const m of client(key).models.list({ limit: 100 })) {
        const eff = m.capabilities?.effort;
        out.push({
          id: m.id,
          name: m.display_name,
          efforts: eff?.supported ? LEVELS.filter((l) => !!eff[l]?.supported) : [],
          ...(m.line ? { line: m.line } : {}),
          ...(m.max_tokens ? { max: m.max_tokens } : {})
        });
      }
      return out;
    } catch (e) {
      throw fail(e);
    }
  },
  ask: async (o: IClaudeAsk) => {
    try {
      const r = await client(o.key)
        .messages.stream(
          {
            model: o.model,
            max_tokens: Math.min(MAX, o.max || MAX),
            messages: [{ role: 'user', content: o.text }],
            ...(o.effort ? { output_config: { effort: o.effort as Level } } : {})
          },
          { signal: o.signal }
        )
        .finalMessage();
      const text = r.content.map((b) => (b.type === 'text' ? b.text : '')).join('');
      if (r.stop_reason === 'refusal') throw { claude: true, message: `refusal ${r.stop_details?.category || ''}`.trim(), why: 'refusal' } as IClaudeFail;
      // 길어서 끊겼어도 온 데까지는 돌려준다(부르는 쪽이 '끝'이 없는 것을 보고 나눠 다시 묻는다)
      if (!text.trim() && r.stop_reason === 'max_tokens') throw { claude: true, message: 'max_tokens', why: 'cut' } as IClaudeFail;
      const u = r.usage;
      return { text, sent: u.input_tokens + (u.cache_creation_input_tokens || 0) + (u.cache_read_input_tokens || 0), got: u.output_tokens };
    } catch (e) {
      throw fail(e);
    }
  }
};
