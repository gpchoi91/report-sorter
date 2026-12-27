import { envName } from './env';
import { Graph } from './graph';
import { IClaudeFail, IClaudeModel } from './claudeEngine';
import { SAVED_DIR, myAppFolder } from './savedMsgs';
import { deleteOldVersions, readJsonTagged, updateJson } from './store';
import { TtAiError, TtAiKind } from './ttAi';

/**
 * 시간표 짜기에서 클로드 쓰기(사용자 요청 2026-12-28): 선생님마다 자기 API 키를 넣고, 키는 본인 원드라이브에만 둔다("각자 키로 하고 각자 원드라이브에만 저장").
 * 초안과 다른 파일이다. 학교 공용 설정, 초안, 사용 기록, 오류 글, 서버 어디에도 키를 넣지 않는다.
 */
export type AiBy = 'copilot' | 'claude';
export interface IClaudeSet {
  v: 1;
  /** 지금 고른 AI */
  by: AiBy;
  key?: string;
  model?: string;
  /** 고른 모델의 갈래(opus 등). 같은 갈래의 새 모델이 나오면 그것을 쓴다(사용자 결정 2026-12-28 "저절로 바꿔주게 하고") */
  line?: string;
  effort?: string;
}
export const claudeFileName = (): string => `${envName('시간표 짜기 클로드 설정')}.json`;
export const claudeWhere = (): string => `내 원드라이브 › ${SAVED_DIR.split('/').join(' › ')} › ${claudeFileName()}`;

/** 키로 보이는 글을 가린다(오류 글에 섞여 나오지 않게) */
export const hideKey = (s: string): string => s.replace(/sk-ant-[\w-]+/g, 'sk-ant-(가림)');
/** 붙여 넣은 글에서 키만(빈칸과 줄바꿈을 뺀다). 키 모양이 아니면 undefined: 다른 비밀번호를 잘못 붙여 바깥으로 보내지 않게 */
export function cleanKey(s: string): string | undefined {
  const k = s.replace(/[\s'"]/g, '');
  return /^sk-ant-[\w-]{10,}$/.test(k) ? k : undefined;
}
export const keyTail = (k: string): string => `••••${k.slice(-4)}`;

function readSet(x: unknown): IClaudeSet {
  const o = (x && typeof x === 'object' ? x : {}) as Partial<IClaudeSet>;
  const str = (v: unknown): string | undefined => (typeof v === 'string' && v ? v : undefined);
  const key = str(o.key) && cleanKey(o.key!);
  const model = str(o.model);
  const line = str(o.line);
  const effort = str(o.effort);
  return { v: 1, by: o.by === 'claude' ? 'claude' : 'copilot', ...(key ? { key } : {}), ...(model ? { model } : {}), ...(line ? { line } : {}), ...(effort ? { effort } : {}) };
}

export class ClaudeStore {
  constructor(private graph: Graph) {}
  public async load(): Promise<IClaudeSet> {
    return readSet((await readJsonTagged<unknown>(this.graph, await myAppFolder(this.graph), claudeFileName())).value);
  }
  /** 바꾼 것만 넣는다(다른 창에서 바꾼 나머지는 그대로). undefined는 그 값을 지운다 */
  public async save(patch: Partial<Omit<IClaudeSet, 'v'>>): Promise<IClaudeSet> {
    const loc = await myAppFolder(this.graph);
    let old: IClaudeSet | undefined;
    const v = await updateJson<unknown>(this.graph, loc, claudeFileName(), (cur) => {
      old = readSet(cur);
      return readSet({ ...old, ...patch });
    });
    // 바꾸거나 지운 키가 파일의 지난 판에 남지 않게. 못 지워도(동의 없음) 새 키는 이미 저장됐으니 조용히 넘어간다
    if (old && old.key && 'key' in patch && old.key !== patch.key) await deleteOldVersions(this.graph, loc, claudeFileName()).catch(() => undefined);
    return readSet(v);
  }
}

// ---------------------------------------------------------------- 모델과 노력

/** 낮은 것부터 */
export const EFFORTS: { [k: string]: string } = { low: '낮음', medium: '중간', high: '높음', xhigh: '아주 높음', max: '최대' };
const LINES: { [k: string]: { name: string; hint: string } } = {
  fable: { name: '페이블', hint: '가장 똑똑하고 가장 비쌈' },
  opus: { name: '오퍼스', hint: '어려운 일에 맞음' },
  sonnet: { name: '소넷', hint: '빠르고 값이 덜 듦' },
  haiku: { name: '하이쿠', hint: '가장 빠르고 쌈' }
};
/** 'Claude Opus 5.6' → '오퍼스 5.6' */
export const modelName = (m: IClaudeModel): string => {
  const l = m.line ? LINES[m.line] : undefined;
  const short = m.name.replace(/^Claude\s+/i, '');
  return l ? short.replace(new RegExp(m.line!, 'i'), l.name) : short;
};
export const modelHint = (m: IClaudeModel): string => (m.line && LINES[m.line] ? LINES[m.line].hint : '');

/** 고를 모델: 갈래마다 가장 새것 하나씩(목록은 새것부터 온다). 갈래를 모르는 것은 전에 고른 것만 */
export function pickModels(l: IClaudeModel[], saved?: string): IClaudeModel[] {
  const seen: { [line: string]: boolean } = {};
  return l.filter((m) => {
    if (!m.line || !LINES[m.line]) return m.id === saved;
    const first = !seen[m.line];
    seen[m.line] = true;
    return first;
  });
}
/** 쓸 모델: 전에 고른 갈래의 가장 새것 → 전에 고른 것 → 오퍼스 → 맨 앞 */
export const modelOf = (l: IClaudeModel[], saved?: string, line?: string): IClaudeModel | undefined => (line && l.filter((m) => m.line === line)[0]) || l.filter((m) => m.id === saved)[0] || l.filter((m) => m.line === 'opus')[0] || l[0];
/** 쓸 노력: 전에 고른 것 → 그 모델에 없으면 바로 아래 단계(요금이 저절로 늘지 않게) → 중간 → 되는 것 가운데 맨 앞. 노력이 없는 모델이면 undefined */
export const effortOf = (m: IClaudeModel | undefined, saved?: string): string | undefined => {
  const l = m ? m.efforts : [];
  const all = Object.keys(EFFORTS);
  const under = all.slice(0, all.indexOf(saved || '') + 1).filter((x) => l.indexOf(x) >= 0);
  return l.filter((x) => x === saved)[0] || under[under.length - 1] || l.filter((x) => x === 'medium')[0] || l[0];
};

// ---------------------------------------------------------------- 오류 글

/** 클로드 오류 → 짧은 한 줄. 상태 번호와 종류로 가리고, 글로 가리는 것은 문서에 다른 길이 없는 것만 */
export function claudeError(e: unknown): TtAiError {
  if (e instanceof TtAiError) return e;
  const x = (e || {}) as Partial<IClaudeFail>;
  const m = String(x.message || e || '');
  const kind = ((): TtAiKind => {
    if (x.why === 'network') return 'offline';
    if (x.why === 'timeout' || x.status === 504 || x.status === 408) return 'slow';
    if (x.why === 'refusal') return 'refused';
    if (x.why === 'cut' || x.status === 413) return 'long';
    // 브라우저에서 바로 부르는 것을 막아 둔 조직(문서: 401이고 글이 'CORS requests are not allowed'로 시작)
    if (x.status === 401 || x.type === 'authentication_error') return /^CORS/i.test(m) ? 'blocked' : 'key';
    if (x.status === 402 || x.type === 'billing_error' || x.code === 'enforced_spend_limit_reached') return 'credit';
    // 남은 금액이 없거나, 콘솔에서 정해 둔 한도에 닿음(문서: 400이고 이 글로 시작)
    if (x.status === 400 && /credit balance|^You have reached your specified/i.test(m)) return 'credit';
    if (x.status === 404 || (x.status === 400 && /data retention/i.test(m))) return 'model';
    if (x.status === 403) return 'denied';
    // 답이 오던 중의 오류는 상태 번호 없이 종류만 온다
    if (x.status === 429 || (x.status && x.status >= 500) || /^(overloaded|rate_limit|api|timeout)_error$/.test(x.type || '')) return 'busy';
    return 'other';
  })();
  return new TtAiError(kind, hideKey([x.status, x.type, x.code, m].filter((v) => !!v).join(' ')), 'claude');
}
