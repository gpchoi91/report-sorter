import * as React from 'react';
import { Graph } from '../services/graph';
import { IClaudeFail, IClaudeModel, claudeEngine, hasClaude } from '../services/claudeEngine';
import { TtAiError } from '../services/ttAi';
import { AiBy, ClaudeStore, IClaudeSet, claudeError, cleanKey, effortOf, modelOf, pickModels } from '../services/ttClaude';
import { useLeaveGuard } from './useLeaveGuard';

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
  /** look = 저장해 둔 키의 모델을 저절로 확인하는 중(다른 것을 눌러도 됨) */
  busy?: 'load' | 'look' | 'check' | 'drop' | 'save';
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
  /** 아직 파일에 못 넣은 것. 다음 저장에 함께 넣는다(키를 못 저장했는데 저장된 것처럼 보이지 않게) */
  const owed = React.useRef<Partial<Omit<IClaudeSet, 'v'>>>({});
  /** 지금 받는 모델 목록 */
  const looking = React.useRef<AbortController | undefined>();

  /** 이 화면의 값만 바꾼다(저장하지 않음) */
  /** 모델 목록 받기를 끝내거나 그만둔다 */
  const halt = (): void => {
    if (!looking.current) return;
    looking.current.abort();
    looking.current = undefined;
    setBusy(undefined);
  };
  /** 저장해 둔 키로 모델을 다시 확인하기(아래에서 넣는다) */
  const said = React.useRef<string | undefined>();
  said.current = note;
  const relook = React.useRef<() => void>(() => undefined);
  const keepOwed = (x: typeof owed.current): void => {
    owed.current = x;
  };
  const show = (s: IClaudeSet): void => {
    now.current = s;
    setSet(s);
  };
  const put = (patch: Partial<Omit<IClaudeSet, 'v'>>): Promise<boolean> => {
    const next = { ...now.current, ...patch };
    show(next);
    const p = line.current.then(async () => {
      const all = { ...owed.current, ...patch };
      owed.current = {};
      try {
        const saved = await store.save(all);
        if (!live.current) return true;
        setNote(undefined);
        // 다른 창에서 키를 바꾸거나 지웠으면 그대로 따른다
        if (line.current === p && saved.key !== now.current.key) {
          halt();
          show({ ...now.current, key: saved.key });
          setModels([]);
          if (saved.key && now.current.by === 'claude') relook.current();
        }
        return true;
      } catch {
        owed.current = { ...all, ...owed.current };
        if (live.current) setNote(UNSAVED);
        return false;
      }
    });
    line.current = p;
    return p;
  };
  /** 이 키로 쓸 수 있는 모델을 받는다. 맞지 않는 키면 까닭을 적고 undefined */
  const learn = async (key: string, how: 'look' | 'check'): Promise<IClaudeModel[] | undefined> => {
    if (looking.current) looking.current.abort();
    const mine = new AbortController();
    looking.current = mine;
    const latest = (): boolean => live.current && looking.current === mine;
    setBusy(how);
    setErr(undefined);
    try {
      const l = await (await claudeEngine()).models(key, mine.signal);
      if (!latest()) return undefined;
      // 갈래를 적기 전에 저장한 것이면 채워 둔다
      const old = now.current.line ? undefined : l.filter((m) => m.id === now.current.model)[0];
      if (old && old.line) void put({ line: old.line });
      const use = pickModels(l, now.current.model);
      if (!use.length) throw claudeError({ claude: true, status: 404, message: 'no models' });
      return use;
    } catch (e) {
      if (latest()) setErr(claudeError(e));
      return undefined;
    } finally {
      if (latest()) halt();
    }
  };

  /** 저장해 둔 키로 쓸 수 있는 모델 */
  const known = async (how: 'look' | 'check'): Promise<IClaudeModel[] | undefined> => {
    const key = now.current.key;
    const l = key && (await learn(key, how));
    if (!l || !live.current || now.current.key !== key) return undefined;
    setModels(l);
    // 같은 갈래의 새 모델이 나왔으면 저장해 둔 것도 바꾼다
    const m = modelOf(l, now.current.model, now.current.line);
    if (m && now.current.model && m.id !== now.current.model) void put({ model: m.id, line: m.line });
    return l;
  };
  relook.current = () => void known('look');

  React.useEffect(() => {
    live.current = true;
    if (can)
      store.load().then(
        (s) => {
          if (!live.current) return;
          show(s);
          setBusy(undefined);
          if (s.by === 'claude' && s.key) void known('look');
        },
        () => {
          if (!live.current) return;
          setBusy(undefined);
          setNote('저장해 둔 클로드 설정을 읽지 못했습니다.');
        }
      );
    return () => {
      live.current = false;
      if (looking.current) looking.current.abort();
    };
  }, [store, can]);

  // 키를 저장하거나 지우는 동안 떠나면 묻는다
  useLeaveGuard(busy === 'save' || busy === 'drop', 'ttClaude');
  const model = modelOf(models, set.model, set.line) || (set.model ? { id: set.model, name: set.model, line: set.line, efforts: set.effort ? [set.effort] : [] } : undefined);
  const effort = effortOf(model, set.effort);
  const ready = set.by === 'copilot' || (!!set.key && !!model && (!busy || busy === 'look') && !open);
  return {
    can,
    by: can ? set.by : 'copilot',
    choose: (by) => {
      if (by === now.current.by) return;
      halt();
      setErr(undefined);
      setOpen(false);
      if (by === 'claude' && !now.current.key) {
        // 키를 저장할 때까지는 이 화면에서만 고른 것으로 둔다
        show({ ...now.current, by });
        return;
      }
      void put({ by });
      if (by === 'claude' && !models.length) void known('look');
    },
    key: set.key,
    models,
    model,
    effort,
    setup: open || !set.key || busy === 'save',
    openSetup: () => {
      halt();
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
        const l = await known('check');
        return l && was ? { key: was, models: l } : undefined;
      }
      const key = cleanKey(text);
      if (!key) {
        setErr('클로드 API 키 모양이 아닙니다. sk-ant-로 시작하는 키를 통째로 붙여 넣어 주세요.');
        return undefined;
      }
      const l = await learn(key, 'check');
      return l && { key, models: l };
    },
    save: async (key, m, e, l) => {
      setErr(undefined);
      setBusy('save');
      setModels(l);
      // 키는 늘 함께 넣는다(앞에 못 저장했거나 다른 창에서 지웠어도 다시 저장되게)
      await put({ by: 'claude', key, model: m && m.id, line: m && m.line, effort: effortOf(m, e) });
      if (!live.current) return;
      setBusy(undefined);
      setOpen(false);
    },
    dropKey: async () => {
      setBusy('drop');
      // 앞의 저장이 끝난 뒤의 모습을 기억해 둔다(지우기가 안 되면 그대로 되돌린다)
      await line.current;
      if (!live.current) return;
      const was = now.current;
      const before = { owed: owed.current, note: said.current };
      setErr(undefined);
      const ok = await put({ by: 'copilot', key: undefined });
      if (!live.current) return;
      setBusy(undefined);
      if (ok) {
        setModels([]);
        setOpen(false);
      } else {
        // 파일에 남아 있는데 지운 것처럼 보이지 않게. 나중에 저절로 지워지지도 않게
        keepOwed(before.owed);
        show(was);
        setNote(before.note);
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
        const u = e as Partial<IClaudeFail>;
        if (live.current && (u.sent || u.got)) setSpent((x) => ({ n: x.n + 1, sent: x.sent + (u.sent || 0), got: x.got + (u.got || 0) }));
        throw claudeError(e);
      }
    }
  };
}
