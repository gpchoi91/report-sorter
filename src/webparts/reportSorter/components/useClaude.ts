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
  /** 저장한 키로 고를 수 있는 모델들 */
  models: IClaudeModel[];
  model?: IClaudeModel;
  effort?: string;
  /** 설정 칸이 열려 있음(키가 없으면 늘 열려 있다) */
  setup: boolean;
  openSetup: () => void;
  closeSetup: () => void;
  /** 붙여 넣은 키를 확인해 쓸 수 있는 모델을 받는다(저장하지 않음). 비우면 저장해 둔 키로. 안 되면 까닭을 err에 적고 undefined */
  check: (text?: string) => Promise<IClaudeFound | undefined>;
  save: (key: string, model: IClaudeModel | undefined, effort: string | undefined, models: IClaudeModel[]) => Promise<void>;
  dropKey: () => Promise<void>;
  busy?: 'load' | 'check' | 'drop' | 'save';
  err?: TtAiError | string;
  clearErr: () => void;
  /** 이 화면을 연 뒤 클로드를 부른 횟수와 쓴 양(토큰) */
  spent: { n: number; sent: number; got: number };
  /** 저장하지 못해 이 화면에서만 쓰는 중 */
  note?: string;
  /** 지금 물을 수 있는지 */
  ready: boolean;
  ask: (text: string, signal: AbortSignal) => Promise<string>;
}
export interface IClaudeFound {
  key: string;
  models: IClaudeModel[];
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
  const [open, setOpen] = React.useState(false);
  const [spent, setSpent] = React.useState({ n: 0, sent: 0, got: 0 });
  const live = React.useRef(true);
  const now = React.useRef(set);
  now.current = set;
  /** 저장은 하나씩 차례로 */
  const line = React.useRef<Promise<unknown>>(Promise.resolve());

  /** 이 화면의 값만 바꾼다(저장하지 않음) */
  const show = (s: IClaudeSet): void => {
    now.current = s;
    setSet(s);
  };
  const put = (patch: Partial<Omit<IClaudeSet, 'v'>>): Promise<boolean> => {
    const next = { ...now.current, ...patch };
    show(next);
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
      return use;
    } catch (e) {
      if (live.current) setErr(claudeError(e));
      return undefined;
    } finally {
      if (live.current) setBusy(undefined);
    }
  };

  /** 저장해 둔 키로 쓸 수 있는 모델 */
  const known = async (): Promise<IClaudeModel[] | undefined> => {
    const key = now.current.key;
    const l = key && (await learn(key));
    if (!l || !live.current || now.current.key !== key) return undefined;
    setModels(l);
    return l;
  };

  React.useEffect(() => {
    live.current = true;
    if (can)
      store.load().then(
        (s) => {
          if (!live.current) return;
          show(s);
          setBusy(undefined);
          if (s.by === 'claude' && s.key) void known();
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
  const ready = set.by === 'copilot' || (!!set.key && !!model && !busy && !open);
  return {
    can,
    by: can ? set.by : 'copilot',
    choose: (by) => {
      if (by === now.current.by) return;
      setErr(undefined);
      setOpen(false);
      if (by === 'claude' && !now.current.key) {
        // 키를 저장할 때까지는 이 화면에서만 고른 것으로 둔다
        show({ ...now.current, by });
        return;
      }
      void put({ by });
      if (by === 'claude' && !models.length) void known();
    },
    key: set.key,
    models,
    model,
    effort,
    setup: open || !set.key,
    openSetup: () => {
      setErr(undefined);
      setOpen(true);
    },
    closeSetup: () => {
      setErr(undefined);
      setOpen(false);
      if (!now.current.key) {
        show({ ...now.current, by: 'copilot' });
      }
    },
    check: async (text) => {
      if (!text || !text.trim()) {
        const was = now.current.key;
        const l = await known();
        return l && was ? { key: was, models: l } : undefined;
      }
      const key = cleanKey(text);
      if (!key) {
        setErr('클로드 API 키 모양이 아닙니다. sk-ant-로 시작하는 키를 통째로 붙여 넣어 주세요.');
        return undefined;
      }
      const l = await learn(key);
      return l && { key, models: l };
    },
    save: async (key, m, e, l) => {
      setErr(undefined);
      setBusy('save');
      await put({ by: 'claude', ...(key === now.current.key ? {} : { key }), model: m && m.id, effort: effortOf(m, e) });
      if (!live.current) return;
      setModels(l);
      setBusy(undefined);
      setOpen(false);
    },
    dropKey: async () => {
      const was = now.current;
      setBusy('drop');
      setErr(undefined);
      const ok = await put({ by: 'copilot', key: undefined });
      if (!live.current) return;
      setBusy(undefined);
      if (ok) {
        setModels([]);
        setOpen(false);
      } else {
        // 파일에 남아 있는데 지운 것처럼 보이지 않게
        show(was);
        setNote(undefined);
        setErr('키를 지우지 못했습니다. 인터넷 연결을 확인하고 다시 눌러 주세요.');
      }
    },
    busy,
    err,
    clearErr: () => setErr(undefined),
    spent,
    note,
    ready,
    ask: async (text, signal) => {
      const key = now.current.key;
      if (!key || !model) throw new TtAiError('key');
      try {
        const r = await (await claudeEngine()).ask({ key, model: model.id, text, signal, ...(effort ? { effort } : {}), ...(model.max ? { max: model.max } : {}) });
        if (live.current) setSpent((x) => ({ n: x.n + 1, sent: x.sent + r.sent, got: x.got + r.got }));
        return r.text;
      } catch (e) {
        throw claudeError(e);
      }
    }
  };
}
