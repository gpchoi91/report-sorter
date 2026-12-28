import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { audit } from '../services/audit';
import { CaStore, ICaFile, ICaSaved, SAVED_MAX, caWhere, emptyFile } from '../services/caStore';
import { CaStuckError, solveAll } from '../services/caSolve';
import { ICaOffer, mustBreak, offers } from '../services/caLeast';
import { CaAt, ICaBad, ICaDraft, JOB_GRADE, METHODS, METHOD_NAME, Method, Pair, broken, draftSum, draftTitle, emptyDraft, gradeName, isEmpty, nextYear, skipped, stops, tidySkip, wipeDraft } from '../services/classAssign';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { CaOff } from '../services/caMask';
import { josa } from '../services/roleGuard';
import { isStoreConflict } from '../services/store';
import { CaAiFill } from './CaAiFill';
import { CaCompare, CaStop } from './CaCompare';
import { CaFixStep } from './CaFixStep';
import { CaLeast, ILeast } from './CaLeast';
import { CaPairs } from './CaPairs';
import { CaSaved } from './CaSaved';
import { CaStudents } from './CaStudents';
import { useConfirm } from './Confirm';
import { Guide } from './Guide';
import { useClaude } from './useClaude';
import { useCaAi } from './useCaAi';
import { useCloseGuard, useLeaveGuard } from './useLeaveGuard';

const SAVE_MS = 1500;
const UNDO_MAX = 30;
const STEPS = ['학생과 성적', '분리·같은 반 배정', '자동으로 나누기', '고치고 받기'];
/** 화면을 떠날 때 보낸 저장. 바로 다시 열면 이것이 끝난 뒤에 읽는다 */
let flushing: Promise<void> | undefined;
/** 떠난 뒤 저장이 안 된 것. 다시 열었을 때 이어서 할지 묻고, 고르시거나 지울 때까지 남겨 둔다 */
let left: { file: ICaFile; /** 그때 마지막으로 읽거나 저장한 것 */ base?: ICaFile } | undefined;
const flag = (r: React.MutableRefObject<boolean>, v: boolean): void => {
  r.current = v;
};
const same = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);

/** 반 배정(담당자와 관리자만): 학생과 성적 → 분리·같은 반 배정 → 자동으로 나누기 → 고치고 받기 */
export default function ClassAssignView(props: { data: IAppData; graph: Graph; config: IAppConfig; dark?: boolean }): React.ReactElement {
  const store = React.useMemo(() => new CaStore(props.graph), [props.graph]);
  const [file, setFile] = React.useState<ICaFile | undefined>();
  const [failed, setFailed] = React.useState<string | undefined>();
  const [step, setStep] = React.useState(0);
  const [msg, setMsg] = React.useState<{ text: string; type: MessageBarType; save?: boolean } | undefined>();
  const [lost, setLost] = React.useState<typeof left>();
  const [saving, setSaving] = React.useState<'saved' | 'wait' | 'busy' | 'bad' | 'conflict'>('saved');
  const [running, setRunning] = React.useState<number | undefined>();
  const [bad, setBad] = React.useState<ICaBad[] | undefined>();
  /** 1순위를 가장 적게 어기는 안을 찾는 중 */
  const [hunting, setHunting] = React.useState(false);
  /** 찾은 안들. 담당자가 고르기 전에는 여기에만 있고 초안에 넣지 않는다 */
  const [offer, setOffer] = React.useState<(ILeast & { sum: string }) | undefined>();
  const [undo, setUndo] = React.useState<CaAt[]>([]);
  const [aiOpen, setAiOpen] = React.useState(false);
  const [wish, setWish] = React.useState('');
  const [fixWish, setFixWish] = React.useState('');
  /** AI에 보낼 글에서 눌러 지우거나 되살린 말. 닫았다 열어도 남고, 학생이나 앱 자료가 바뀌면 낱말 자리가 달라질 수 있어 버린다 */
  const [marks, setMarks] = React.useState<{ of: unknown[]; wish: CaOff; fix: CaOff }>({ of: [], wish: {}, fix: {} });
  /** 자료를 통째로 바꾼 횟수(첫 화면의 적던 칸을 새로 그리게) */
  const [epoch, setEpoch] = React.useState(0);
  /** 이어서 하기로 가져온 것이 아직 저장되지 않음 */
  const taken = React.useRef(false);
  /** 저장한 반 배정 화면에서 받을 것. undefined면 그 화면이 아님 */
  const [shelf, setShelf] = React.useState<string | undefined>();
  const [wiping, setWiping] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const who = useClaude(props.graph);
  const ai = useCaAi({ graph: props.graph, config: props.config, data: props.data, who });
  const top = React.useRef<HTMLDivElement>(null);
  const live = React.useRef(true);
  const now = React.useRef<ICaFile | undefined>();
  /** 마지막으로 읽거나 저장한 것 */
  const base = React.useRef<ICaFile | undefined>();
  const turn = React.useRef(0);

  // ---- 저장: 고친 뒤 잠깐 쉬면 저절로. 저장하는 동안 더 고치면 끝난 뒤 한 번 더
  const dirty = React.useRef(false);
  const saveBusy = React.useRef<Promise<void> | undefined>();
  const stuck = React.useRef(false);
  const timer = React.useRef<ReturnType<typeof setTimeout> | undefined>();
  /** 성적과 분리 목록을 지우는 동안은 고치지도 저장하지도 않는다(지운 것이 다시 저장되지 않게) */
  const wipeOn = React.useRef(false);
  const based = (f: ICaFile): void => {
    base.current = f;
  };
  const save = async (): Promise<void> => {
    if (saveBusy.current) return saveBusy.current;
    if (wipeOn.current || stuck.current || !dirty.current || !now.current) return undefined;
    const go = async (): Promise<void> => {
      while (dirty.current && !stuck.current && now.current) {
        dirty.current = false;
        if (live.current) setSaving('busy');
        const f = now.current;
        try {
          await store.save(f);
          based(f);
          if (taken.current) left = undefined;
          flag(taken, false);
        } catch (e) {
          flag(dirty, true);
          if (isStoreConflict(e)) {
            flag(stuck, true);
            if (live.current) setSaving('conflict');
          } else if (live.current) {
            setSaving('bad');
            setMsg({ save: true, type: MessageBarType.error, text: `저장하지 못했습니다. ${friendlyError(e)} 고친 내용은 이 화면에 남아 있습니다.` });
          }
          return;
        }
      }
      if (!live.current) return;
      setSaving('saved');
      setMsg((m) => (m && m.save ? undefined : m));
    };
    saveBusy.current = go().finally(() => (saveBusy.current = undefined));
    return saveBusy.current;
  };
  const put = (f: ICaFile): void => {
    now.current = f;
  };
  const saveRef = React.useRef(save);
  saveRef.current = save;
  const changeFile = React.useCallback((fn: (f: ICaFile) => ICaFile): void => {
    if (!now.current || wipeOn.current) return;
    const next = fn(now.current);
    if (next === now.current) return;
    now.current = next;
    setFile(next);
    dirty.current = true;
    if (!stuck.current) setSaving('wait');
    if (timer.current) clearTimeout(timer.current);
    timer.current = setTimeout(() => void saveRef.current(), SAVE_MS);
  }, []);
  const change = React.useCallback((fn: (d: ICaDraft) => ICaDraft): void => changeFile((f) => {
    const d = tidySkip(fn(f.now));
    return d === f.now ? f : { ...f, now: d };
  }), [changeFile]);

  const load = React.useCallback(async (): Promise<void> => {
    turn.current++;
    setFailed(undefined);
    setRunning(undefined);
    try {
      if (flushing) await flushing;
      const f = (await store.load()) || emptyFile();
      if (!live.current) return;
      setLost(left);
      stuck.current = false;
      dirty.current = false;
      now.current = f;
      base.current = f;
      taken.current = false;
      setFile(f);
      setEpoch((x) => x + 1);
      setUndo([]);
      setSaving('saved');
      setMsg(undefined);
      setBad(undefined);
      setOffer(undefined);
      setShelf(undefined);
      setStep((s) => (s === 3 && !f.now.at ? 0 : s));
    } catch (e) {
      if (live.current) setFailed(friendlyError(e));
    }
  }, [store]);
  React.useEffect(() => {
    live.current = true;
    void load();
    return () => {
      live.current = false;
      turn.current++;
      if (timer.current) clearTimeout(timer.current);
      // 기다리던 저장은 화면을 떠날 때 바로 보낸다
      const wiped = wipeOn.current;
      const mine: Promise<void> = Promise.all([flushing, saveRef.current()])
        .then(() => {
          if (!dirty.current || wiped || !now.current) return;
          // 아직 고르지 않은 앞의 것은 저장한 반 배정 하나로 남겨 둔다
          const f = now.current;
          const was = left && !taken.current ? left : undefined;
          const before = was && !isEmpty(was.file.now) && !same(was.file.now, f.now) ? [{ id: `s${Date.now().toString(36)}`, name: '지난번에 저장하지 못한 것', at: new Date().toISOString(), draft: was.file.now } as ICaSaved] : [];
          const has = (l: ICaSaved[] | undefined, id: string): boolean => !!l && l.some((s) => s.id === id);
          const more = was ? was.file.saved.filter((s) => !has(was.base && was.base.saved, s.id) && !has(f.saved, s.id)) : [];
          left = { file: { ...f, saved: before.concat(more, f.saved) }, base: base.current };
        })
        .finally(() => {
          if (flushing === mine) flushing = undefined;
        });
      flushing = mine;
    };
  }, [load]);
  useCloseGuard(saving !== 'saved');
  useLeaveGuard(
    wiping ? 'busy' : (running !== undefined || saving === 'conflict' || saving === 'bad' || !!wish.trim() || !!fixWish.trim() || !!ai.busy) && 'dirty',
    'classAssign',
    running !== undefined ? '반을 나누는 중입니다. 나가면 나누던 것은 사라집니다. 나갈까요?' : undefined
  );

  const toTop = (): void => {
    setTimeout(() => top.current && top.current.scrollIntoView && top.current.scrollIntoView({ block: 'start' }));
  };
  const { stop: stopAi, clearErr } = ai;
  /** 다른 화면으로: 묻던 AI는 멈추고 지난 알림은 치운다(저장이 안 된 것은 남긴다) */
  const leave = (): void => {
    stopAi();
    clearErr();
    setMsg((m) => (m && m.save ? m : undefined));
  };
  const toShelf = (id: string): void => {
    leave();
    setOffer(undefined);
    setShelf(id);
    toTop();
  };
  const go = (n: number): void => {
    leave();
    setStep(n);
    setShelf(undefined);
    setAiOpen(false);
    setBad(undefined);
    setOffer(undefined);
    toTop();
  };
  const tell = (text: string, type: MessageBarType = MessageBarType.success): void => setMsg({ text, type });

  if (failed)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 열기" onClick={() => void load()} />}>
        저장해 둔 반 배정을 열지 못했습니다. {failed}
      </MessageBar>
    );
  if (!file) return <Spinner size={SpinnerSize.large} label="저장해 둔 반 배정을 여는 중..." />;
  const draft = file.now;
  const stale = !!draft.plans && draft.plans.sum !== draftSum(draft);

  const stop = (): void => {
    turn.current++;
    setHunting(false);
    setRunning(undefined);
  };
  /** 고른 안(또는 예외 없이 나뉜 것)을 초안에 넣는다 */
  const accept = (d: ICaDraft, o: ICaOffer): void => {
    change((x) => {
      if (draftSum(x) !== draftSum(d)) return x;
      const next: ICaDraft = { ...x, skip: o.pairs };
      if (!o.pairs.length) delete next.skip;
      return { ...next, plans: { sum: draftSum(next), at: o.at }, at: o.at.auto, method: 'auto', edited: undefined };
    });
    setUndo([]);
    audit('classAssign', o.pairs.length ? '1순위 예외를 두고 반 나눔' : '반 나눔', d.list.length);
  };
  /** 1순위를 가장 적게 어기는 안을 찾아 창에 보여 준다. never = 담당자가 안 된다고 한 쌍 */
  const hunt = async (d: ICaDraft, never: Pair[], mind: () => boolean): Promise<void> => {
    setHunting(true);
    const r = await offers(d, never, Math.floor(Math.random() * 1e9), (x) => mind() && setRunning(x), () => !mind());
    if (!r || !mind()) return;
    const free = r.list.filter((o) => !o.pairs.length)[0];
    if (free) {
      setOffer(undefined);
      accept(d, free);
    } else if (r.list.length || never.length) setOffer({ draft: d, sum: draftSum(d), never, ...r });
    else tell('1순위가 서로 많이 얽혀 있어 나눌 수 있는 안을 찾지 못했습니다. 꼭 분리하지 않아도 되는 쌍을 2순위로 옮기거나 반 수를 바꿔 주세요.', MessageBarType.warning);
  };
  const run = async (): Promise<void> => {
    if (running !== undefined || !now.current) return;
    const d = now.current.now;
    const why = stops(d);
    // 1순위끼리 얽힌 것만 남았으면 가장 적게 어기는 안을 보여 준다. 나머지는 먼저 고쳐야 한다
    const tight = why.length > 0 && why.every((x) => x.kind === 'clique');
    if (why.length && !tight) {
      setBad(why);
      return;
    }
    if (d.edited && !(await ask(`손으로 ${d.edited}번 고친 결과가 있습니다. 다시 나누면 고친 것이 사라집니다. 다시 나눌까요?`, '다시 나누기'))) return;
    const mine = ++turn.current;
    const mind = (): boolean => live.current && mine === turn.current;
    setMsg(undefined);
    setBad(undefined);
    setOffer(undefined);
    setHunting(tight);
    setRunning(0);
    try {
      await new Promise((resolve) => setTimeout(resolve, 0));
      if (tight || mustBreak(d)) {
        await hunt(d, [], mind);
        return;
      }
      try {
        const r = await solveAll(d, Math.floor(Math.random() * 1e9), (x) => mind() && setRunning(x), () => !mind());
        // 앞서 고른 예외 가운데 이제 모두 다른 반이 된 쌍은 다시 반드시 분리로 돌린다
        if (r && mind()) accept(d, { pairs: skipped(d).filter(([a, b]) => METHODS.some((m) => r.at[m][a] === r.at[m][b])), at: r.at });
      } catch (e) {
        if (!(e instanceof CaStuckError)) throw e;
        if (mind()) await hunt(d, [], mind);
      }
    } catch {
      if (mind()) tell('나누지 못했습니다. 다시 한 번 눌러 주세요.', MessageBarType.error);
    } finally {
      if (mind()) {
        setRunning(undefined);
        setHunting(false);
      }
    }
  };
  /** 안 되는 쌍을 더하거나 지우고 다시 찾는다(창은 그대로 둔다) */
  const again = async (never: Pair[]): Promise<void> => {
    if (!offer || running !== undefined) return;
    const mine = ++turn.current;
    const mind = (): boolean => live.current && mine === turn.current;
    setRunning(0);
    try {
      await hunt(offer.draft, never, mind);
    } catch {
      if (mind()) setOffer(undefined);
      if (mind()) tell('안을 다시 찾지 못했습니다. 다시 한 번 눌러 주세요.', MessageBarType.error);
    } finally {
      if (mind()) {
        setRunning(undefined);
        setHunting(false);
      }
    }
  };
  const closeOffer = (): void => {
    stop();
    setOffer(undefined);
  };
  const choose = async (m: Method): Promise<void> => {
    if (!draft.plans || draft.method === m) return;
    if (draft.edited && !(await ask(`손으로 ${draft.edited}번 고친 것이 사라집니다. ${METHOD_NAME[m]} 결과로 바꿀까요?`, '바꾸기'))) return;
    change((d) => (d.plans ? { ...d, method: m, at: d.plans.at[m], edited: undefined } : d));
    setUndo([]);
  };
  const setAt = (at: CaAt): void => {
    if (!draft.at || broken(draft, at).length > broken(draft, draft.at).length) return;
    setUndo([draft.at].concat(undo).slice(0, UNDO_MAX));
    change((d) => ({ ...d, at, edited: (d.edited || 0) + 1 }));
  };

  // ---- 저장한 반 배정
  const mineSaved = file.saved.filter((s) => s.id === file.from)[0];
  /** 저장하지 않은 고침이 있는지 */
  const loosework = !isEmpty(draft) && !(mineSaved && same(mineSaved.draft, draft));
  const freeName = (d: ICaDraft): string => {
    const base = draftTitle(d);
    const has = (n: string): boolean => file.saved.some((s) => s.name === n);
    if (!has(base)) return base;
    const by = d.method ? `${base} (${METHOD_NAME[d.method]})` : base;
    if (!has(by)) return by;
    let n = 2;
    while (has(`${base} (${n})`)) n++;
    return `${base} (${n})`;
  };
  /** 지금 것을 저장한 목록에 넣은 파일. 열어 고치던 것이면 그 자리에(apart면 따로 하나 더). 가득 차면 undefined */
  const kept = (f: ICaFile, apart?: boolean): ICaFile | undefined => {
    const at = new Date().toISOString();
    const was = apart ? undefined : f.saved.filter((s) => s.id === f.from)[0];
    if (was) return { ...f, saved: f.saved.map((s) => (s === was ? { ...s, at, draft: f.now } : s)) };
    if (f.saved.length >= SAVED_MAX) return undefined;
    const id = `s${Date.now().toString(36)}`;
    return { ...f, from: id, saved: [{ id, name: freeName(f.now), at, draft: f.now } as ICaSaved].concat(f.saved) };
  };
  const full = (): void => tell(`저장한 반 배정이 ${SAVED_MAX}개라 더 넣을 수 없습니다. 쓰지 않는 것을 지운 뒤 다시 저장해 주세요.`, MessageBarType.warning);
  const keep = async (apart?: boolean): Promise<void> => {
    if (!draft.at || broken(draft, draft.at).length || !now.current) return;
    let other = apart;
    if (mineSaved && !apart && !same(mineSaved.draft, draft)) {
      let quit = false;
      const over = await ask(`'${mineSaved.name}'${josa(mineSaved.name, '을', '를')} 열어 고치고 있습니다. 어떻게 저장할까요?`, '고친 것으로 바꾸기', { cancelText: '따로 하나 더 저장', title: '저장하기', onDismiss: () => (quit = true) });
      if (quit) return;
      other = !over;
    }
    if (!now.current) return;
    const next = kept(now.current, other);
    if (!next) {
      toShelf('now');
      full();
      return;
    }
    changeFile(() => next);
    toShelf(next.from!);
    await saveRef.current();
    if (dirty.current) return;
    audit('classAssign', '반 배정 저장', draft.list.length);
    if (live.current) tell('저장했습니다. 언제든 다시 열어 고칠 수 있습니다.');
  };
  /** 지금 것을 비우거나 바꾸기 전에: 저장해 둘지 묻는다. 그만두면 false */
  const settle = async (): Promise<boolean> => {
    if (!loosework) return true;
    let quit = false;
    const stay = await ask(`지금 하던 반 배정에 저장하지 않은 것이 있습니다.${mineSaved ? `\n저장해 두면 '${mineSaved.name}'${josa(mineSaved.name, '은', '는')} 그대로 두고 따로 하나 더 저장합니다.` : ''}`, '저장해 두고 계속', { cancelText: '저장하지 않고 계속', title: '지금 것을 저장해 둘까요?', onDismiss: () => (quit = true) });
    if (quit || !now.current) return false;
    if (!stay) return true;
    const next = kept(now.current, true);
    if (!next) {
      full();
      return false;
    }
    changeFile(() => next);
    return true;
  };
  const forget = (): void => {
    left = undefined;
    setLost(undefined);
  };
  /** 저장하지 못한 채 나갔던 것을 이어서: 지금 파일에 저장해 둔 것은 지키고 하던 것만 가져온다 */
  const takeLost = async (was: NonNullable<typeof left>): Promise<void> => {
    if (running !== undefined || wiping || !(await settle()) || left !== was) return;
    const l = was.file;
    const old = was.base ? was.base.saved : [];
    const by = (x: ICaSaved[], id: string): ICaSaved | undefined => x.filter((s) => s.id === id)[0];
    const f = now.current;
    if (!f) return;
    // 그 사이 다른 창에서 바꾸지 않은 것은 그때 고친 대로(이름, 확정, 지움까지), 바뀐 것은 지금 저장된 대로
    const rest = f.saved.reduce((x: ICaSaved[], s) => {
      const calm = by(old, s.id) && same(by(old, s.id), s);
      const mine = calm ? by(l.saved, s.id) : s;
      return mine ? x.concat(mine) : x;
    }, []);
    const saved = l.saved.filter((s) => !by(f.saved, s.id) && !by(old, s.id)).concat(rest);
    if (saved.length > SAVED_MAX) {
      toShelf('now');
      full();
      return;
    }
    changeFile(() => ({ v: 1, now: l.now, saved, ...(l.from && saved.some((s) => s.id === l.from) ? { from: l.from } : {}) }));
    setUndo([]);
    setWish('');
    setFixWish('');
    // 남겨 둔 것은 저장이 된 뒤에 치운다
    flag(taken, true);
    setLost(undefined);
    setEpoch((x) => x + 1);
    go(l.now.at ? 3 : 0);
  };
  const start = async (grade: 1 | 2 | 3): Promise<void> => {
    if (!(await settle())) return;
    changeFile((f) => ({ v: 1, now: emptyDraft(nextYear(), grade), saved: f.saved }));
    setUndo([]);
    setWish('');
    setFixWish('');
    setMsg(undefined);
    go(0);
  };
  const open = async (s: ICaSaved): Promise<void> => {
    if (s.id === file.from && !loosework) {
      go(draft.at ? 3 : 0);
      return;
    }
    if (!(await settle())) return;
    changeFile((f) => {
      const hit = f.saved.filter((x) => x.id === s.id)[0];
      return hit ? { ...f, now: hit.draft, from: hit.id } : f;
    });
    setUndo([]);
    setWish('');
    setFixWish('');
    setMsg(undefined);
    go(s.draft.at ? 3 : 0);
  };
  const fix = (s: ICaSaved): void =>
    changeFile((f) => ({
      ...f,
      // 한 학년도의 한 학년에 확정은 하나만
      saved: f.saved.map((x) => {
        const next = { ...x };
        delete next.fixed;
        if (x.id === s.id) return s.fixed ? next : { ...next, fixed: true };
        return x.draft.year === s.draft.year && x.draft.grade === s.draft.grade ? next : x;
      })
    }));
  const drop = async (s: ICaSaved): Promise<void> => {
    if (!(await ask(`'${s.name}'${josa(s.name, '을', '를')} 지울까요? 되돌릴 수 없습니다.`, '지우기', { danger: true }))) return;
    changeFile((f) => ({ v: 1, now: f.now, saved: f.saved.filter((x) => x.id !== s.id), ...(f.from && f.from !== s.id ? { from: f.from } : {}) }));
    if (shelf === s.id) setShelf('now');
  };
  const wipe = async (): Promise<void> => {
    const l = file.saved.filter((s) => s.draft.at && !broken(s.draft, s.draft.at).length);
    const lose = file.saved.length - l.length;
    if (
      !(await ask(
        `저장한 반 배정 ${l.length}개에서 성적, 분리, 같은 반, 따로 챙길 학생 표시를 지우고 새 반 명단만 남깁니다. 되돌릴 수 없습니다.${loosework ? '\n• 지금 하던 것은 저장하지 않아 모두 지워집니다.' : ''}${lose ? `\n• 다 나누지 않고 저장한 ${lose}개는 모두 지워집니다.` : ''}`,
        '지우기',
        { title: '성적과 분리 목록을 지울까요?', danger: true }
      ))
    )
      return;
    if (!now.current || !live.current) return;
    const next: ICaFile = { v: 1, now: emptyDraft(nextYear(), now.current.now.grade), saved: l.map((s) => ({ ...s, draft: wipeDraft(s.draft) })) };
    setWiping(true);
    leave();
    if (timer.current) clearTimeout(timer.current);
    try {
      // 하던 저장이 끝난 뒤에
      if (saveBusy.current) await saveBusy.current;
      flag(wipeOn, true);
      const how = await store.wipe(next);
      put(next);
      based(next);
      left = undefined;
      if (live.current) setLost(undefined);
      flag(dirty, how === 'again');
      if (!live.current) return;
      setFile(next);
      setSaving(how === 'again' ? 'bad' : 'saved');
      setUndo([]);
      setWish('');
      setFixWish('');
      setShelf(next.saved[0] ? next.saved[0].id : 'now');
      tell(
        how === 'again'
          ? "성적과 분리 목록은 지웠습니다. 남긴 반 명단을 아직 제자리에 저장하지 못했습니다. 위의 '다시 저장'을 눌러 주세요."
          : how === 'gone'
          ? '성적과 분리 목록을 지우고 반 명단만 남겼습니다. 원드라이브의 지난 버전에서도 지웠습니다.'
          : '성적과 분리 목록을 지우고 반 명단만 남겼습니다. 다만 원드라이브의 지난 버전에는 남아 있을 수 있습니다. 원드라이브에서 반 배정 파일의 버전 기록을 열어 지난 버전을 지워 주세요.',
        how === 'gone' ? MessageBarType.success : MessageBarType.warning
      );
      audit('classAssign', '성적과 분리 목록 지움');
    } catch (e) {
      if (!live.current) return;
      if (isStoreConflict(e)) {
        stuck.current = true;
        setSaving('conflict');
      } else tell(`지우지 못했습니다. ${friendlyError(e)}`, MessageBarType.error);
    } finally {
      flag(wipeOn, false);
      if (live.current) setWiping(false);
    }
  };

  const done = [draft.list.length > 0 && !stops(draft).some((x) => x.kind !== 'clique' && x.kind !== 'clash'), !!draft.plans, !!draft.plans && !stale, !!mineSaved && !loosework];
  const of = [draft.list, props.data];
  const marked = marks.of.every((x, i) => x === of[i]) && marks.of.length ? marks : { of, wish: {}, fix: {} };
  const all = { graph: props.graph, config: props.config, data: props.data, ai, ask };
  const next = (n: number, off?: boolean): React.ReactElement => (
    <button type="button" className={`${tt.btn} ${tt.pri} ${n === 2 ? tt.wide : ''}`} style={{ minHeight: 48, padding: '8px 24px', marginTop: 0 }} disabled={off} onClick={() => go(n)}>
      다음: {STEPS[n]} →
    </button>
  );
  return (
    <div className={`${tt.tt} ${css.ca} ${props.dark ? `${tt.dark} ${css.dark}` : ''}`}>
      {askEl}
      <Guide id="classAssign" />
      <div className={tt.top}>
        <span className={tt.icon} aria-hidden="true">
          🏫
        </span>
        <h2>반 배정</h2>
        <span className={tt.aiTag}>{gradeName(draft.grade)}</span>
        <span className={tt.lock}>🔒 반 배정 담당자에게만 보임</span>
        <span className={`${tt.saved} ${saving === 'bad' || saving === 'conflict' ? tt.savedBad : ''}`} role="status" title={caWhere()}>
          {saving === 'saved' ? (isEmpty(draft) ? '' : '저장됨') : saving === 'bad' ? '저장 못 함' : saving === 'conflict' ? '저장 멈춤' : '저장하는 중…'}
        </span>
        {saving === 'bad' && (
          <button type="button" className={tt.btn} onClick={() => void save()}>
            다시 저장
          </button>
        )}
        {shelf === undefined && (file.saved.length > 0 || !!draft.at) && running === undefined && (
          <button type="button" className={tt.btn} onClick={() => toShelf('now')}>
            💾 저장한 반 배정{file.saved.length ? ` ${file.saved.length}` : ''}
          </button>
        )}
      </div>
      <div ref={top} />
      {saving === 'conflict' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 12 } }} actions={<DefaultButton text="다시 불러오기" onClick={() => void load()} />}>
          다른 창이나 기기에서 반 배정을 먼저 고쳤습니다. 그쪽 내용을 덮지 않으려고 저장을 멈췄습니다. 다시 불러오면 이 화면에서 마지막에 고친 것은 사라집니다.
        </MessageBar>
      )}
      {lost && (
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          styles={{ root: { marginBottom: 12 } }}
          actions={
            <div>
              <DefaultButton
                text="그때 것으로 이어서 하기"
                disabled={wiping || running !== undefined}
                onClick={() => void takeLost(lost)}
              />{' '}
              <DefaultButton text="버리기" disabled={wiping} onClick={forget} />
            </div>
          }
        >
          지난번에 나가면서 저장하지 못한 것이 있습니다. 아래는 지금 원드라이브에 저장되어 있는 것입니다.
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline styles={{ root: { marginBottom: 12 }, innerText: { wordBreak: 'keep-all' } }} onDismiss={() => setMsg(undefined)} dismissButtonAriaLabel="닫기">
          {msg.text}
        </MessageBar>
      )}
      <div className={tt.steps} role="group" aria-label="반 배정 순서">
        {STEPS.map((s, i) => (
          <button key={s} type="button" className={`${tt.step} ${step === i ? tt.stepOn : done[i] ? tt.stepOk : ''}`} aria-current={step === i ? 'step' : undefined} disabled={wiping || (running !== undefined && i !== step)} onClick={() => go(i)}>
            <i aria-hidden="true">{done[i] && step !== i ? '✓' : i + 1}</i>
            {s}
          </button>
        ))}
      </div>
      {shelf !== undefined ? (
        <CaSaved
          now={draft}
          saved={file.saved}
          from={file.from}
          target={shelf}
          setTarget={(id) => (setMsg(undefined), setShelf(id))}
          open={(s) => void open(s)}
          fresh={() => void start(draft.grade)}
          rename={(s, name) => changeFile((f) => ({ ...f, saved: f.saved.map((x) => (x.id === s.id ? { ...x, name } : x)) }))}
          fix={fix}
          drop={(s) => void drop(s)}
          wipe={() => void wipe()}
          back={isEmpty(draft) ? undefined : () => setShelf(undefined)}
          busy={wiping}
        />
      ) : (
        <>
          {step === 0 && (
            <>
              <CaStudents key={`${epoch}|${draft.grade}`} draft={draft} change={change} ask={ask} students={props.data.students || []} toGrade={(g) => void start(g)} jobFirst={file.saved.map((s) => (s.draft.grade === JOB_GRADE ? s.draft.range.j : undefined)).filter((r) => !!r)[0]} />
              <div className={tt.foot}>
                <span className={tt.push}>{next(1, !draft.list.length)}</span>
              </div>
            </>
          )}
          {step === 1 &&
            (!draft.list.length ? (
              <Empty text="학생을 먼저 넣어 주세요." go={() => go(0)} to={STEPS[0]} />
            ) : aiOpen ? (
              <CaAiFill
                {...all}
                draft={draft}
                change={change}
                wish={wish}
                setWish={setWish}
                off={marked.wish}
                setOff={(x) => setMarks({ ...marked, wish: x })}
                close={(t) => {
                  setAiOpen(false);
                  leave();
                  if (t) tell(t);
                  toTop();
                }}
              />
            ) : (
              <CaPairs draft={draft} change={change} toAi={() => (leave(), setAiOpen(true), toTop())} next={next(2)} />
            ))}
          {step === 2 &&
            (!draft.list.length ? (
              <Empty text="학생을 먼저 넣어 주세요." go={() => go(0)} to={STEPS[0]} />
            ) : (
              <CaCompare {...all} draft={draft} running={running} hunting={hunting} run={() => void run()} stop={stop} stale={stale} choose={(m) => void choose(m)} toTop={toTop} next={next(3, !draft.at)} />
            ))}
          {step === 3 &&
            (!draft.at ? (
              <Empty text="아직 나눈 결과가 없습니다." go={() => go(2)} to={STEPS[2]} />
            ) : (
              <CaFixStep
                {...all}
                draft={draft}
                stale={stale}
                set={setAt}
                undo={
                  undo.length
                    ? () => {
                        const back = undo[0];
                        setUndo(undo.slice(1));
                        change((d) => ({ ...d, at: back, edited: d.edited && d.edited > 1 ? d.edited - 1 : undefined }));
                      }
                    : undefined
                }
                save={() => void keep()}
                book={() => toShelf('now')}
                toPlan={() => go(2)}
                wish={fixWish}
                setWish={setFixWish}
                off={marked.fix}
                setOff={(x) => setMarks({ ...marked, fix: x })}
              />
            ))}
        </>
      )}
      {offer && (
        <CaLeast
          {...offer}
          busy={running !== undefined}
          again={(l) => void again(l)}
          choose={(o) => {
            const d = offer.draft;
            setOffer(undefined);
            if (!now.current || draftSum(now.current.now) !== offer.sum) {
              tell('그 사이 넣은 내용이 바뀌었습니다. 다시 나눠 주세요.', MessageBarType.warning);
              return;
            }
            accept(d, o);
            tell(`고르신 1순위 ${o.pairs.length}쌍만 예외로 두고 나눴습니다. 나머지 1순위는 모두 지켰습니다.`);
          }}
          edit={() => (closeOffer(), go(1))}
          close={closeOffer}
        />
      )}
      {bad && (
        <CaStop
          draft={draft}
          bad={bad}
          change={(fn) => {
            change(fn);
            // 고친 뒤 남은 것만 다시 보인다
            const rest = now.current ? stops(now.current.now) : [];
            // 1순위끼리 얽힌 것만 남았으면 이어서 가장 적게 어기는 안을 찾는다
            const tight = rest.length > 0 && rest.every((x) => x.kind === 'clique');
            setBad(rest.length && !tight ? rest : undefined);
            if (tight) void run();
          }}
          close={() => setBad(undefined)}
          toStep={go}
        />
      )}
    </div>
  );
}

function Empty(p: { text: string; to: string; go: () => void }): React.ReactElement {
  return (
    <div className={`${tt.card} ${tt.none}`}>
      <p style={{ marginTop: 0 }}>{p.text}</p>
      <button type="button" className={`${tt.btn} ${tt.pri}`} style={{ marginTop: 12 }} onClick={p.go}>
        {p.to}
        {josa(p.to, '으로', '로')} 가기
      </button>
    </div>
  );
}
