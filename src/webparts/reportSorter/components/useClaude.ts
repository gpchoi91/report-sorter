import * as React from 'react';
import { Graph } from '../services/graph';
import { IClaudeModel, claudeEngine, hasClaude } from '../services/claudeEngine';
import { TtAiError } from '../services/ttAi';
import { AiBy, ClaudeStore, IClaudeSet, claudeError, cleanKey, effortOf, modelOf, pickModels } from '../services/ttClaude';

export interface IClaudeUse {
  /** 클로드를 고를 수 있는 화면인지(웹 버전) */
  can: boolean;
  by: AiBy;
  choose: (by: AiBy) => void;
  key?: string;
  /** 고를 모델들(키를 확인한 뒤) */
  models: IClaudeModel[];
  model?: IClaudeModel;
  effort?: string;
  setModel: (id: string) => void;
  setEffort: (e: string) => void;
  /** 키를 확인하고 저장한다. 맞지 않으면 저장하지 않고 false */
  saveKey: (text: string) => Promise<boolean>;
  dropKey: () => Promise<void>;
  /** 모델 목록 다시 받기 */
  check: () => void;
  busy?: 'load' | 'check' | 'drop';
  err?: TtAiError | string;
  /** 저장하지 못해 이 화면에서만 쓰는 중 */
  note?: string;
  /** 지금 물을 수 있는지 */
  ready: boolean;
  ask: (text: string, signal: AbortSignal) => Promise<string>;
}
const UNSAVED = '내 원드라이브에 저장하지 못해 이 화면에서만 씁니다.';

/** 코파일럿과 클로드 중 고른 것, 클로드의 키·모델·노력. 채우기와 말로 고치기가 함께 쓰게 시간표 짜기 맨 위에서 쥔다 */
export function useClaude(graph: Graph): IClaudeUse {
  const can = hasClaude();
  const store = React.useMemo(() => new ClaudeStore(graph), [graph]);
  const [set, setSet] = React.useState<IClaudeSet>({ v: 1, by: 'copilot' });
  const [models, setModels] = React.useState<IClaudeModel[]>([]);
  const [busy, setBusy] = React.useState<IClaudeUse['busy']>(can ? 'load' : undefined);
  const [err, setErr] = React.useState<TtAiError | string | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const live = React.useRef(true);
  const now = React.useRef(set);
  now.current = set;
  /** 저장은 하나씩 차례로 */
  const line = React.useRef<Promise<unknown>>(Promise.resolve());

  const put = (patch: Partial<Omit<IClaudeSet, 'v'>>): Promise<boolean> => {
    const next = { ...now.current, ...patch };
    now.current = next;
    setSet(next);
    const p = line.current.then(() => store.save(patch)).then(
      () => {
        if (live.current) setNote(undefined);
        return true;
      },
      () => {
        if (live.current) setNote(UNSAVED);
        return false;
      }
    );
    line.current = p;
    return p;
  };
  /** 이 키로 쓸 수 있는 모델을 받는다. 맞지 않는 키면 까닭을 적고 undefined */
  const learn = async (key: string): Promise<IClaudeModel[] | undefined> => {
    setBusy('check');
    setErr(undefined);
    try {
      const l = await (await claudeEngine()).models(key);
      if (!live.current) return undefined;
      const use = pickModels(l, now.current.model);
      if (!use.length) throw claudeError({ claude: true, status: 404, message: 'no models' });
      setModels(use);
      return use;
    } catch (e) {
      if (live.current) setErr(claudeError(e));
      return undefined;
    } finally {
      if (live.current) setBusy(undefined);
    }
  };

  React.useEffect(() => {
    live.current = true;
    if (can)
      store.load().then(
        (s) => {
          if (!live.current) return;
          now.current = s;
          setSet(s);
          setBusy(undefined);
          if (s.by === 'claude' && s.key) void learn(s.key);
        },
        () => {
          if (!live.current) return;
          setBusy(undefined);
          setNote('저장해 둔 클로드 설정을 읽지 못했습니다.');
        }
      );
    return () => {
      live.current = false;
    };
  }, [store, can]);

  const model = modelOf(models, set.model) || (set.model ? { id: set.model, name: set.model, efforts: set.effort ? [set.effort] : [] } : undefined);
  const effort = effortOf(model, set.effort);
  const ready = set.by === 'copilot' || (!!set.key && !!model && !busy);
  return {
    can,
    by: can ? set.by : 'copilot',
    choose: (by) => {
      if (by === now.current.by) return;
      setErr(undefined);
      void put({ by });
      if (by === 'claude' && now.current.key && !models.length) void learn(now.current.key);
    },
    key: set.key,
    models,
    model,
    effort,
    setModel: (id) => void put({ model: id, effort: effortOf(models.filter((m) => m.id === id)[0], now.current.effort) }),
    setEffort: (e) => void put({ effort: e }),
    saveKey: async (text) => {
      const key = cleanKey(text);
      if (!key) {
        setErr('클로드 API 키 모양이 아닙니다. sk-ant-로 시작하는 키를 통째로 붙여 넣어 주세요.');
        return false;
      }
      const l = await learn(key);
      if (!l) return false;
      const m = modelOf(l, now.current.model);
      await put({ key, model: m && m.id, effort: effortOf(m, now.current.effort) });
      return true;
    },
    dropKey: async () => {
      const was = now.current.key;
      setBusy('drop');
      setErr(undefined);
      const ok = await put({ key: undefined });
      if (!live.current) return;
      setBusy(undefined);
      if (ok) setModels([]);
      else {
        // 파일에 남아 있는데 지운 것처럼 보이지 않게
        now.current = { ...now.current, key: was };
        setSet(now.current);
        setNote(undefined);
        setErr('키를 지우지 못했습니다. 인터넷 연결을 확인하고 다시 눌러 주세요.');
      }
    },
    check: () => {
      if (now.current.key) void learn(now.current.key);
    },
    busy,
    err,
    note,
    ready,
    ask: async (text, signal) => {
      const key = now.current.key;
      if (!key || !model) throw new TtAiError('key');
      try {
        return await (await claudeEngine()).ask({ key, model: model.id, text, signal, ...(effort ? { effort } : {}), ...(model.max ? { max: model.max } : {}) });
      } catch (e) {
        throw claudeError(e);
      }
    }
  };
}
