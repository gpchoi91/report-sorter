import * as React from 'react';
import { IAppConfig, IAppData, isAdmin } from '../services/config';
import { Graph } from '../services/graph';
import { TtAiError, ttAiError } from '../services/ttAi';
import { AiBy } from '../services/ttClaude';
import { IAiBase } from './TtAi';
import { IClaudeUse } from './useClaude';

export interface ICaAi extends IAiBase {
  by: AiBy;
  /** 묻고 답을 돌려준다. 안 되면 err에 짧은 까닭을 두고 undefined. read는 답을 읽는 일(모양이 다르면 오류를 던진다) */
  ask: <T>(text: string, read: (answer: string, by: AiBy) => T) => Promise<T | undefined>;
}
/** 반 배정에서 코파일럿이나 클로드에 한 번 묻기. 고른 AI와 키 설정은 시간표 짜기와 함께 쓴다 */
export function useCaAi(o: { graph: Graph; config: IAppConfig; data: IAppData; who: IClaudeUse }): ICaAi {
  const { who, graph } = o;
  const [busy, setBusy] = React.useState<{ done: number; total: number; by: AiBy } | undefined>();
  const [err, setErr] = React.useState<TtAiError | undefined>();
  const turn = React.useRef(0);
  const cut = React.useRef<AbortController | undefined>();
  const live = React.useRef(true);
  const stop = React.useCallback((): void => {
    turn.current++;
    if (cut.current) cut.current.abort();
    cut.current = undefined;
  }, []);
  React.useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
      stop();
    };
  }, [stop]);
  const by = busy ? busy.by : who.by;
  return {
    who,
    by,
    name: by === 'claude' ? '클로드' : '코파일럿',
    admin: isAdmin(o.config, o.data),
    busy,
    err,
    clearErr: () => setErr(undefined),
    stop: () => {
      stop();
      setBusy(undefined);
    },
    ask: async (text, read) => {
      if (busy) return undefined;
      const use = who.by;
      const abort = new AbortController();
      cut.current = abort;
      const n = ++turn.current;
      const mine = (): boolean => live.current && n === turn.current;
      setErr(undefined);
      setBusy({ done: 0, total: 0, by: use });
      try {
        const answer = use === 'claude' ? await who.ask(text, abort.signal) : await graph.askCopilot(text);
        return mine() ? read(answer, use) : undefined;
      } catch (e) {
        let x = ttAiError(e);
        // 403은 라이선스가 없는 것인지 한 번 더 본다(시간표 짜기와 같게)
        if (use === 'copilot' && x.kind === 'denied' && (await graph.hasCopilotLicense().catch(() => undefined)) === false) x = new TtAiError('license', x.raw);
        if (mine()) setErr(x);
        return undefined;
      } finally {
        if (mine()) setBusy(undefined);
      }
    }
  };
}
