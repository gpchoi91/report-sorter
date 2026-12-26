import * as React from 'react';
import { IAppConfig, IAppData, isAdmin } from '../services/config';
import { Graph } from '../services/graph';
import { loadSchedule } from '../services/scheduleSource';
import { ITtDraft, teachersOf } from '../services/ttMake';
import { AiAnswers, IAiAsk, IAiRaw, IAiResult, TtAiError, aiDefaults, askTt, buildAi, ttAiError } from '../services/ttAi';
import { ITtSheet, maskSheets, maskText, readTtFile, sheetText, studentNamesIn } from '../services/ttRead';

export interface IAiFile {
  id: number;
  name: string;
  /** 읽는 중이면 하는 일 */
  busy?: string;
  err?: string;
  sheets?: ITtSheet[];
}

export interface ITtAi {
  files: IAiFile[];
  add: (l: File[]) => void;
  drop: (id: number) => void;
  wish: string;
  setWish: (t: string) => void;
  /** 자료에서 가리는 학생 이름 */
  hidden: string[];
  /** 가린 이름이 사실은 선생님이라고 알려 줌 */
  unhide: (n: string) => void;
  /** 학생 명단을 못 읽어 이름을 가리지 못함 */
  noRoster: boolean;
  busy?: { done: number; total: number };
  err?: TtAiError;
  clearErr: () => void;
  run: () => void;
  stop: () => void;
  result?: IAiResult;
  on: { [id: string]: boolean };
  setOn: (id: string, v: boolean) => void;
  setAll: (ids: string[], v: boolean) => void;
  answers: AiAnswers;
  answer: (a: IAiAsk, i: number) => void;
  /** 읽은 것을 지우고 처음 모습으로(올린 자료와 적은 말은 clear일 때만 지움) */
  close: (clear?: boolean) => void;
  admin: boolean;
}

/** 코파일럿으로 채우기·말로 고치기의 상태. 화면(단계)을 옮겨 다녀도 올린 자료와 적은 말이 남게 시간표 짜기 맨 위에서 쥔다 */
export function useTtAi(o: { draft: ITtDraft | undefined; graph: Graph; config: IAppConfig; data: IAppData }): ITtAi {
  const { draft, graph, config, data } = o;
  const [files, setFiles] = React.useState<IAiFile[]>([]);
  const [wish, setWish] = React.useState('');
  const [names, setNames] = React.useState<string[]>([]);
  const [shown, setShown] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState<{ done: number; total: number } | undefined>();
  const [err, setErr] = React.useState<TtAiError | undefined>();
  const [got, setGot] = React.useState<{ raw: IAiRaw; sheets: ITtSheet[] } | undefined>();
  const [answers, setAnswers] = React.useState<AiAnswers>({});
  const [picked, setPicked] = React.useState<{ [id: string]: boolean }>({});
  const live = React.useRef(true);
  const seq = React.useRef(0);
  const ids = React.useRef(0);
  const asked = React.useRef<Promise<void> | undefined>();
  React.useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
      seq.current++;
    };
  }, []);

  /** 선생님 이름(학생과 이름이 같아도 가리지 않게)은 지금 시간표에서 한 번만 읽는다 */
  const learnNames = (): Promise<void> => {
    if (!asked.current)
      asked.current = loadSchedule(graph, config, data)
        .then((s) => {
          if (live.current && s.teacher) setNames(s.teacher.rows.map((r) => r.name));
        })
        .catch(() => undefined);
    return asked.current;
  };
  const add = (l: File[]): void => {
    setErr(undefined);
    void learnNames();
    l.forEach((f) => {
      const id = ++ids.current;
      const put = (x: Partial<IAiFile>): void => {
        if (live.current) setFiles((now) => now.map((y) => (y.id === id ? { id, name: f.name, ...x } : y)));
      };
      setFiles((now) => now.concat({ id, name: f.name, busy: '읽는 중...' }));
      readTtFile(f, (s) => put({ busy: s })).then(
        (sheets) => put({ sheets }),
        (e) => put({ err: (e as Error).name === 'CertReadError' ? (e as Error).message : '파일을 읽지 못했습니다. 엑셀로 저장해 다시 올려 주세요.' })
      );
    });
  };
  const sheets = React.useMemo(() => files.reduce((a: ITtSheet[], f) => a.concat(f.sheets || []), []), [files]);
  const staff = React.useMemo(
    () => names.concat(draft ? teachersOf(draft) : [], (data.homerooms || []).map((h) => h.teacherName), shown),
    [names, draft, data.homerooms, shown]
  );
  const hidden = React.useMemo(() => studentNamesIn(`${sheetText(sheets)}\n${wish}`, data.students || [], staff), [sheets, wish, data.students, staff]);
  const base = React.useMemo(() => (draft && got ? buildAi(draft, got.raw, got.sheets, answers) : undefined), [draft, got, answers]);
  const on = React.useMemo(() => (base ? { ...aiDefaults(base), ...picked } : {}), [base, picked]);

  const ask = async (use: ITtSheet[], text: string, keep?: IAiRaw): Promise<void> => {
    if (!draft || busy) return;
    const n = ++seq.current;
    const mine = (): boolean => live.current && n === seq.current;
    setErr(undefined);
    setBusy({ done: 0, total: 0 });
    try {
      await learnNames();
      if (!mine()) return;
      const cleaned = maskSheets(use, hidden);
      const raw = await askTt({
        ask: (t) => graph.askCopilot(t),
        licensed: () => graph.hasCopilotLicense(),
        draft,
        sheets: cleaned,
        wish: maskText(text, hidden),
        on: (done, total) => mine() && setBusy({ done, total }),
        stopped: () => !mine()
      });
      if (!mine()) return;
      if (keep) setGot((g) => g && { ...g, raw: { got: keep.got.concat(raw.got), failed: keep.failed.concat(raw.failed) } });
      else {
        setGot({ raw, sheets: cleaned });
        setAnswers({});
        setPicked({});
      }
    } catch (e) {
      if (mine()) setErr(ttAiError(e));
    } finally {
      if (mine()) setBusy(undefined);
    }
  };
  return {
    files,
    add,
    drop: (id) => setFiles((l) => l.filter((x) => x.id !== id)),
    wish,
    setWish,
    hidden,
    unhide: (n) => setShown((l) => l.concat(n)),
    noRoster: !(data.students || []).length,
    busy,
    err,
    clearErr: () => setErr(undefined),
    run: () => void ask(sheets, wish),
    stop: () => {
      seq.current++;
      setBusy(undefined);
    },
    result: base,
    on,
    setOn: (id, v) => setPicked((p) => ({ ...p, [id]: v })),
    setAll: (l, v) =>
      setPicked((p) => {
        const next = { ...p };
        l.forEach((id) => (next[id] = v));
        return next;
      }),
    answers,
    answer: (a, i) => {
      if (!a.again) {
        setAnswers((x) => ({ ...x, [a.id]: i }));
        return;
      }
      if (!got) return;
      // 코파일럿이 물은 것: 고른 답을 적은 말에 붙여 그 부분만 다시 묻는다
      const text = `${wish.trim()}\n(${a.text} ${a.options[i]})`.trim();
      setWish(text);
      const left = got.raw.got.filter((x) => x.sheet >= 0).map((x) => ({ ...x, lines: x.lines.filter((l) => !(l.kind === '질문' && l.f[0] === a.text)) }));
      void ask([], text, { got: left, failed: got.raw.failed.filter((x) => x !== '적은 내용') });
    },
    close: (clear) => {
      seq.current++;
      setBusy(undefined);
      setErr(undefined);
      setGot(undefined);
      setAnswers({});
      setPicked({});
      if (clear) {
        setFiles([]);
        setWish('');
      }
    },
    admin: isAdmin(config, data)
  };
}
