import * as React from 'react';
import { IAppConfig, IAppData, isAdmin } from '../services/config';
import { Graph } from '../services/graph';
import { loadSchedule } from '../services/scheduleSource';
import { ITtDraft, staffOf } from '../services/ttMake';
import { WISH, AiAnswers, IAiAsk, IAiRaw, IAiResult, TtAiError, aiDefaults, answerText, askTt, buildAi, putTeachers, ttAiError } from '../services/ttAi';
import { IClaudeUse } from './useClaude';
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
  /** 고른 AI(코파일럿·클로드)와 그 설정 */
  who: IClaudeUse;
  /** 이 답을 준(또는 지금 고른) AI 이름 */
  name: string;
  by: IClaudeUse['by'];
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
  /** 올린 자료와 적은 말을 그때 것으로 되살린다(채운 것을 되돌릴 때). 그 뒤에 새로 적은 것이 있으면 건드리지 않고 false(force면 새로 적은 것을 바꾼다) */
  restore: (old: { files: IAiFile[]; wish: string }, force?: boolean) => boolean;
  /** 떠나면 잃는 것이 있음 */
  dirty: boolean;
  admin: boolean;
}

/** 코파일럿으로 채우기·말로 고치기의 상태. 화면(단계)을 옮겨 다녀도 올린 자료와 적은 말이 남게 시간표 짜기 맨 위에서 쥔다 */
export function useTtAi(o: { draft: ITtDraft | undefined; graph: Graph; config: IAppConfig; data: IAppData; who: IClaudeUse }): ITtAi {
  const { draft, graph, config, data, who } = o;
  const [files, setFiles] = React.useState<IAiFile[]>([]);
  const [wish, setWish] = React.useState('');
  const [names, setNames] = React.useState<string[]>([]);
  const [shown, setShown] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState<{ done: number; total: number; by: IClaudeUse['by'] } | undefined>();
  const [err, setErr] = React.useState<TtAiError | undefined>();
  const [got, setGot] = React.useState<{ raw: IAiRaw; sheets: ITtSheet[]; by: IClaudeUse['by'] } | undefined>();
  const [answers, setAnswers] = React.useState<AiAnswers>({});
  const [picked, setPicked] = React.useState<{ [id: string]: boolean }>({});
  const live = React.useRef(true);
  const seq = React.useRef(0);
  const ids = React.useRef(0);
  const asked = React.useRef<Promise<string[]> | undefined>();
  /** 물음에 고른 답(적은 말에는 보이지 않게 따로 두고 함께 보낸다) */
  const said = React.useRef<string[]>([]);
  /** 그만두면 클로드에 보낸 것도 끊는다(값이 드니까) */
  const cut = React.useRef<AbortController | undefined>();
  const halt = (): void => {
    seq.current++;
    if (cut.current) cut.current.abort();
    cut.current = undefined;
  };
  React.useEffect(() => {
    live.current = true;
    return () => {
      live.current = false;
      seq.current++;
      if (cut.current) cut.current.abort();
    };
  }, []);
  // 다른 AI를 고르거나 클로드 설정을 열면 앞의 안내는 지운다
  React.useEffect(() => setErr(undefined), [who.by, who.setup]);

  /** 선생님 이름(학생과 이름이 같아도 가리지 않게)은 지금 시간표에서 한 번만 읽는다 */
  const learnNames = (): Promise<string[]> => {
    if (!asked.current)
      asked.current = loadSchedule(graph, config, data)
        .then((s) => {
          const l = s.teacher ? s.teacher.rows.map((r) => r.name) : [];
          if (live.current) setNames(l);
          return l;
        })
        .catch(() => []);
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
    () => names.concat(draft ? staffOf(draft) : [], (data.homerooms || []).map((h) => h.teacherName), shown),
    [names, draft, data.homerooms, shown]
  );
  const hidden = React.useMemo(() => studentNamesIn(`${sheetText(sheets)}\n${wish}`, data.students || [], staff), [sheets, wish, data.students, staff]);
  const base = React.useMemo(() => (draft && got ? buildAi(draft, got.raw, got.sheets, answers) : undefined), [draft, got, answers]);
  const on = React.useMemo(() => (base ? { ...aiDefaults(base), ...picked } : {}), [base, picked]);

  const ask = async (use: ITtSheet[], text: string, keep?: IAiRaw): Promise<boolean> => {
    if (!draft || busy) return false;
    // 다시 물을 때는 앞의 답을 준 AI에 묻는다(그 사이 다른 단계에서 AI를 바꿨어도)
    const by = keep && got ? got.by : who.by;
    // 학교 밖으로 나가는 것이라, 학생 이름을 가릴 수 없으면 자료를 보내지 않는다
    if (by === 'claude' && use.length && !(data.students || []).length) {
      setErr(new TtAiError('roster'));
      return false;
    }
    const abort = new AbortController();
    cut.current = abort;
    const n = ++seq.current;
    const mine = (): boolean => live.current && n === seq.current;
    setErr(undefined);
    setBusy({ done: 0, total: 0, by });
    try {
      const known = await learnNames();
      if (!mine()) return false;
      // 화면에 보이던 목록이 아니라 방금 읽은 선생님 이름까지 넣어 다시 고른다
      const all = staff.concat(known);
      const cover = studentNamesIn(`${sheetText(use)}\n${text}`, data.students || [], all);
      const cleaned = maskSheets(use, cover, all);
      const raw = await askTt({
        by,
        ask: (t) => (by === 'claude' ? who.ask(t, abort.signal) : graph.askCopilot(t)),
        licensed: by === 'claude' ? undefined : () => graph.hasCopilotLicense(),
        // 다시 물을 때는 자료에서 찾은 선생님도 알려 준다
        draft: keep && base ? putTeachers(draft, base.teachers) : draft,
        sheets: cleaned,
        wish: maskText(text, cover, all),
        on: (done, total) => mine() && setBusy({ done, total, by }),
        stopped: () => !mine()
      });
      if (!mine()) return false;
      if (keep) setGot((g) => g && { ...g, raw: { got: keep.got.concat(raw.got), failed: keep.failed.concat(raw.failed), cut: (keep.cut || []).concat(raw.cut || []), ...(raw.why || (keep.failed.length && keep.why) ? { why: raw.why || keep.why } : {}) } });
      else {
        setGot({ raw, sheets: cleaned, by });
        setAnswers({});
        setPicked({});
      }
      return true;
    } catch (e) {
      // 함께 묻던 나머지도 끊는다
      abort.abort();
      if (mine()) setErr(ttAiError(e));
      return false;
    } finally {
      if (mine()) setBusy(undefined);
    }
  };
  const now = busy ? busy.by : got ? got.by : who.by;
  return {
    who,
    by: now,
    name: now === 'claude' ? '클로드' : '코파일럿',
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
    run: () => {
      said.current = [];
      void ask(sheets, wish);
    },
    stop: () => {
      halt();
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
      // 코파일럿이 물은 것: 고른 답을 적은 말에 붙여 그 부분만 다시 묻는다. 답을 받은 뒤에만 남겨 두 번 붙지 않게
      const more = said.current.concat(answerText(got.raw, a.text, a.options[i]));
      const text = [wish.trim(), ...more].join('\n').trim();
      const left = got.raw.got.filter((x) => x.sheet >= 0).map((x) => ({ ...x, lines: x.lines.filter((l) => !(l.kind === '질문' && l.f[0] === a.text)) }));
      void ask([], text, { got: left, failed: got.raw.failed.filter((x) => x !== WISH), cut: (got.raw.cut || []).filter((x) => x !== WISH), why: got.raw.why }).then((ok) => {
        if (ok) said.current = more;
      });
    },
    close: (clear) => {
      halt();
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
    restore: (old, force) => {
      if (force) {
        halt();
        setBusy(undefined);
        setErr(undefined);
        setGot(undefined);
      } else if (busy || got || files.length || wish.trim()) return false;
      setFiles(old.files);
      setWish(old.wish);
      return true;
    },
    dirty: !!busy || !!got || files.length > 0 || !!wish.trim(),
    admin: isAdmin(config, data)
  };
}
