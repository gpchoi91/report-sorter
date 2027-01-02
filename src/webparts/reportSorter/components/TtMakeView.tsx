import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import css from './TtMake.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { isStoreConflict } from '../services/store';
import { ITtDraft, ITtPlan, draftSum, emptyDraft, isBlank, movedCells, precheck, staffOf } from '../services/ttMake';
import { ITtRun, runTt } from '../services/ttRun';
import { TtStore, ttWhere } from '../services/ttStore';
import { applyAi } from '../services/ttAi';
import { useConfirm } from './Confirm';
import { Guide } from './Guide';
import { TtAiFix } from './TtAi';
import { TtFix } from './TtFix';
import { TtHours } from './TtHours';
import { ITtRunning, TtPlanStep } from './TtPlan';
import { TtRules } from './TtRules';
import { useCloseGuard, useLeaveGuard } from './useLeaveGuard';
import { useClaude } from './useClaude';
import { IAiFile, useTtAi } from './useTtAi';

/** 짜는 시간(다 맞으면 일찍 끝남) */
const RUN_MS = 30000;
/** 말로 고친 뒤 조금만 옮겨 다시 짜는 시간 */
const NEAR_MS = 15000;
/** 고친 뒤 저장까지 */
const SAVE_MS = 1500;
const UNDO_MAX = 30;
const STEPS = ['시수', '조건', '자동으로 짜기', '고치고 받기'];

interface IMsg {
  text: string;
  type: MessageBarType;
  more?: string[];
  /** 바로 앞으로 되돌리기 */
  back?: boolean;
}

interface IBack {
  was: ITtDraft;
  after: ITtDraft;
  fix: boolean;
  /** 그때 적어 둔 말과 올린 자료 */
  typed: { files: IAiFile[]; wish: string };
  /** 그때까지 손으로 고친 것(되돌리기) */
  undo: ITtPlan[];
  /** 모두 비우기였으면 그때 말로 고치기에 적어 둔 것 */
  wipe?: IBack['typed'];
  /** 채운 뒤 보여 준 글(다시 맨 위로 오면 또 보여 준다) */
  text?: string;
}
const same = (a: ITtDraft, b: ITtDraft): boolean => a === b || JSON.stringify(a) === JSON.stringify(b);

/** 시간표 짜기(관리자·담당자·이 기능을 연 부서 선생님만): 시수 → 조건 → 자동으로 짜기 → 고치고 받기 */
export default function TtMakeView(props: { data: IAppData; graph: Graph; config: IAppConfig; dark?: boolean }): React.ReactElement {
  const store = React.useMemo(() => new TtStore(props.graph), [props.graph]);
  const [draft, setDraft] = React.useState<ITtDraft | undefined>();
  const [failed, setFailed] = React.useState<string | undefined>();
  const [step, setStep] = React.useState(0);
  const [msg, setMsg] = React.useState<IMsg | undefined>();
  const [saving, setSaving] = React.useState<'saved' | 'wait' | 'busy' | 'bad' | 'conflict'>('saved');
  const [running, setRunning] = React.useState<ITtRunning | undefined>();
  const [undo, setUndo] = React.useState<ITtPlan[]>([]);
  const [open, setOpen] = React.useState<{ t: string; n: number } | undefined>();
  const [ask, askEl] = useConfirm();
  const run = React.useRef<ITtRun | undefined>();
  const top = React.useRef<HTMLDivElement>(null);
  const live = React.useRef(true);
  const now = React.useRef<ITtDraft | undefined>();
  now.current = draft;
  const who = useClaude(props.graph);
  const fill = useTtAi({ draft, graph: props.graph, config: props.config, data: props.data, who });
  const fix = useTtAi({ draft, graph: props.graph, config: props.config, data: props.data, who });
  /** 코파일럿으로 바꾸기 앞의 초안들(되돌리기, 최근 것부터). after = 바꾼 바로 뒤의 모습 */
  const [backs, setBacks] = React.useState<IBack[]>([]);
  const back: IBack | undefined = backs[0];
  /** 말로 고치기의 결과(그 칸 안에 보여 준다) */
  const [note, setNote] = React.useState<{ at: ITtDraft; text: string; warn?: boolean; more?: string[] } | undefined>();
  /** 모두 비우거나 그것을 되돌리면 시수 화면도 처음 모습으로 */
  const [fresh, setFresh] = React.useState(0);
  const era = React.useRef(0);
  const ais = React.useRef({ fill, fix });
  ais.current = { fill, fix };
  /** 다시 불러오면 짜던 것의 결과를 버린다 */
  const turn = React.useRef(0);

  // ---- 저장: 고친 뒤 잠깐 쉬면 저절로. 저장하는 동안 더 고치면 끝난 뒤 한 번 더
  const dirty = React.useRef(false);
  const saveBusy = React.useRef(false);
  const stuck = React.useRef(false);
  const timer = React.useRef<ReturnType<typeof setTimeout> | undefined>();
  const flag = (r: { current: boolean }, on: boolean): void => {
    r.current = on;
  };
  const show = (s: typeof saving): void => {
    if (live.current) setSaving(s);
  };
  const save = async (): Promise<void> => {
    if (saveBusy.current || stuck.current || !dirty.current || !now.current) return;
    saveBusy.current = true;
    dirty.current = false;
    show('busy');
    try {
      await store.save(now.current);
      show(dirty.current ? 'wait' : 'saved');
    } catch (e) {
      dirty.current = true;
      if (isStoreConflict(e)) {
        flag(stuck, true);
        show('conflict');
      } else {
        show('bad');
        if (live.current) setMsg({ type: MessageBarType.error, text: `저장하지 못했습니다. ${friendlyError(e)} 고친 내용은 이 화면에 남아 있습니다.` });
      }
      return;
    } finally {
      flag(saveBusy, false);
    }
    if (dirty.current) void save();
  };
  const saveRef = React.useRef(save);
  saveRef.current = save;
  const change = React.useCallback((fn: (d: ITtDraft) => ITtDraft): void => {
    setDraft((d) => (d ? fn(d) : d));
    dirty.current = true;
    if (!stuck.current) setSaving('wait');
    if (timer.current) clearTimeout(timer.current);
    timer.current = setTimeout(() => void saveRef.current(), SAVE_MS);
  }, []);

  const load = React.useCallback(async (): Promise<void> => {
    turn.current++;
    era.current++;
    if (run.current) run.current.stop();
    setFailed(undefined);
    try {
      const d = await store.load();
      if (!live.current) return;
      stuck.current = false;
      dirty.current = false;
      setDraft(d || emptyDraft());
      setUndo([]);
      setBacks([]);
      setNote(undefined);
      setSaving('saved');
      setMsg(undefined);
    } catch (e) {
      if (live.current) setFailed(friendlyError(e));
    }
  }, [store]);
  React.useEffect(() => {
    live.current = true;
    void load();
    return () => {
      live.current = false;
      if (run.current) run.current.stop();
      if (timer.current) clearTimeout(timer.current);
      // 기다리던 저장은 화면을 떠날 때 바로 보낸다
      void saveRef.current();
    };
  }, [load]);
  const typed = fill.dirty || fix.dirty;
  // 저절로 저장하는 중(wait·busy)에는 떠나도 바로 보내므로 창을 닫을 때만 묻는다
  useCloseGuard(saving !== 'saved');
  // 떠나면 짜던 시간표와 적던 글이 사라진다
  useLeaveGuard((!!running || saving === 'conflict' || saving === 'bad' || typed) && 'dirty', 'ttMake', running ? '시간표를 짜는 중입니다. 나가면 짜던 것과 적던 내용은 사라집니다. 나갈까요?' : undefined);

  const tell = (text: string, type: MessageBarType = MessageBarType.info, more?: string[]): void => setMsg({ text, type, more });
  // 아래쪽에서 눌러도 알림 글과 새 화면의 처음부터 보이게(다 그려진 뒤에)
  const toTop = (): void => {
    setTimeout(() => top.current && top.current.scrollIntoView && top.current.scrollIntoView({ block: 'start' }));
  };
  const go = (n: number): void => {
    setStep(n);
    setOpen(undefined);
    toTop();
  };

  /** 짜기. near를 주면 그 시간표에서 꼭 필요한 수업만 옮긴다(from = 그 시간표를 짠 초안) */
  const solve = async (d0: ITtDraft, near?: ITtPlan, from?: ITtDraft): Promise<void> => {
    const input: ITtDraft = { ...d0, plan: undefined };
    const mine = ++turn.current;
    setMsg(undefined);
    setRunning({ ratio: 0, miss: -1 });
    const setRun = (r: ITtRun | undefined): ITtRun | undefined => (run.current = r);
    try {
      const plan = await setRun(runTt(input, near ? NEAR_MS : RUN_MS, Math.floor(Math.random() * 1e9), (o) => live.current && setRunning((r) => (r ? { ...r, ...o } : r)), near))!.result;
      if (!live.current || mine !== turn.current) return;
      const next: ITtDraft = { ...d0, plan: near && near.edited ? { ...plan, edited: near.edited } : plan };
      change(() => next);
      setUndo([]);
      if (near) {
        const lost = (p: ITtPlan): number => p.miss.reduce((a, m) => a + m.n, 0);
        const moved = Object.keys(movedCells({ ...(from || d0), plan: near }, next)).length;
        setBacks((l) => (l.length ? [{ ...l[0], after: next }].concat(l.slice(1)) : l));
        if (lost(plan) > lost(near)) setNote({ at: next, warn: true, text: `다시 짰지만 ${lost(plan)}시간을 넣지 못했습니다. '3. 자동으로 짜기'에서 처음부터 다시 짜면 더 들어갈 수 있습니다.` });
        else setNote({ at: next, text: moved ? `다시 짰습니다. 반마다 초록으로 표시한 칸, 모두 ${moved}칸이 바뀌었습니다.` : '새 조건에 이미 맞아서 바뀐 수업이 없습니다.' });
      }
    } catch (e) {
      if (!live.current || mine !== turn.current) return;
      if (near) setNote({ at: d0, warn: true, text: friendlyError(e) });
      else tell(friendlyError(e), MessageBarType.error);
    } finally {
      setRun(undefined);
      if (live.current) setRunning(undefined);
    }
  };
  const start = async (): Promise<void> => {
    if (!draft || run.current) return;
    if (draft.plan && draft.plan.edited && !(await ask(`손으로 ${draft.plan.edited}번 고친 시간표가 있습니다. 다시 짜면 고친 것이 사라집니다. 다시 짤까요?`, '다시 짜기'))) return;
    setBacks([]);
    setNote(undefined);
    await solve(draft);
  };
  const stop = (): void => {
    setRunning((r) => (r ? { ...r, stopping: true } : r));
    if (run.current) run.current.stop();
  };

  const undoAi = async (): Promise<void> => {
    if (!back || !draft) return;
    if ((!same(back.after, draft) || (back.wipe && typed)) && !(await ask('그 뒤에 고친 것도 함께 사라집니다. 되돌릴까요?', '되돌리기'))) return;
    const was = back.was;
    // 읽고 있던 것이 되돌린 뒤에 들어오지 않게
    era.current++;
    change(() => was);
    setUndo(back.undo);
    setBacks((l) => l.slice(1));
    setNote(undefined);
    const kept = (back.fix ? fix : fill).restore(back.typed, !!back.wipe);
    const before = backs[1];
    if (back.wipe) {
      fix.restore(back.wipe, true);
      setFresh((n) => n + 1);
      setOpen(undefined);
      tell('비우기 전으로 되돌렸습니다.');
    } else if (!back.fix) tell(`채우기 바로 앞으로 되돌렸습니다.${kept ? ' 올린 자료와 적은 내용은 그대로 있습니다.' : ''}`);
    else if (before && !before.fix && before.text) setMsg({ type: MessageBarType.success, text: before.text, back: true });
    else setMsg(undefined);
  };
  /** 시수·조건·짠 시간표·올린 자료·적은 말을 모두 비운다(누를 때만. 짜다 만 초안을 저절로 비우지는 않는다) */
  const wipe = async (): Promise<void> => {
    if (!draft || running) return;
    const n = staffOf(draft).length;
    if (!(await ask(`${n ? `선생님 ${n}명의 시수와 ` : ''}조건, 짠 시간표, 올린 자료와 적은 내용이 모두 비워집니다.\n지금 학교에서 쓰는 시간표는 바뀌지 않습니다.`, '모두 비우기', { title: '모두 비우고 새로 시작할까요?', danger: true }))) return;
    if (!live.current || !now.current) return;
    const was = now.current;
    const next = emptyDraft();
    // 읽던 중인 파일은 되돌려도 이어 읽지 못해 뺀다
    const typedOf = (a: typeof fill): IBack['typed'] => ({ files: a.files.filter((f) => !f.busy), wish: a.wish });
    const text = "모두 비웠습니다. 시수부터 새로 넣으세요. 반 수와 교시 수, 자율·동아리 시간은 '2. 조건'에서 정합니다.";
    const last: IBack = { was, after: next, fix: false, wipe: typedOf(ais.current.fix), typed: typedOf(ais.current.fill), undo, text };
    era.current++;
    ais.current.fill.close(true);
    ais.current.fix.close(true);
    change(() => next);
    setUndo([]);
    setNote(undefined);
    setBacks((l) => [last].concat(l).slice(0, UNDO_MAX));
    setFresh((n) => n + 1);
    go(0);
    setMsg({ type: MessageBarType.success, text, back: true });
  };
  const applyFill = (): void => {
    if (!draft || !fill.result) return;
    const next = applyAi(draft, fill.result, fill.on);
    setUndo([]);
    change(() => next);
    const n = fill.result.teachers.filter((x) => fill.on[x.id] && x.state !== 'same').length;
    const c = fill.result.conds.filter((x) => fill.on[x.id]).length;
    const text = `${[n ? `선생님 ${n}명의 시수` : '', c ? `조건 ${c}개` : ''].filter((x) => !!x).join('와 ')}를 채웠습니다. 아래에서 확인하고, 조건은 '2. 조건'에서 볼 수 있습니다.`;
    setBacks((l) => [{ was: draft, after: next, fix: false, typed: { files: fill.files, wish: fill.wish }, undo, text } as IBack].concat(l).slice(0, UNDO_MAX));
    fill.close(true);
    setMsg({ type: MessageBarType.success, text, back: true });
    toTop();
  };
  const applyFix = (): void => {
    if (!draft || !draft.plan || !fix.result || run.current) return;
    const next = applyAi(draft, fix.result, fix.on);
    const bad = precheck(next).filter((x) => x.stop);
    if (bad.length) {
      setNote({ at: draft, warn: true, text: '이대로는 짤 수 없습니다. 아래를 먼저 고쳐 주세요.', more: bad.map((x) => x.text) });
      return;
    }
    setNote(undefined);
    setBacks((l) => [{ was: draft, after: next, fix: true, typed: { files: fix.files, wish: fix.wish }, undo } as IBack].concat(l).slice(0, UNDO_MAX));
    fix.close(true);
    change(() => next);
    void solve(next, draft.plan, draft);
  };

  if (failed)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 열기" onClick={() => void load()} />}>
        초안을 열지 못했습니다. {failed}
      </MessageBar>
    );
  if (!draft) return <Spinner size={SpinnerSize.large} label="초안을 여는 중..." />;

  const done = [draft.jobs.length > 0, draft.jobs.length > 0 && (step > 1 || !!draft.plan), !!draft.plan && draft.plan.sum === draftSum(draft), false];
  const year = new Date();
  const title = `새 시간표 초안 ${year.getFullYear()}-${`0${year.getMonth() + 1}`.slice(-2)}-${`0${year.getDate()}`.slice(-2)}`;
  return (
    <div className={`${css.tt} ${props.dark ? css.dark : ''}`}>
      {askEl}
      <div className={css.top}>
        <span className={css.icon} aria-hidden="true">
          🧩
        </span>
        <h2>시간표 짜기</h2>
        <span className={css.lock}>🔒 정해진 선생님께만 보임</span>
        <span className={`${css.saved} ${saving === 'bad' || saving === 'conflict' ? css.savedBad : ''}`} role="status" title={ttWhere()}>
          {saving === 'saved' ? (isBlank(draft) ? '' : '저장됨') : saving === 'bad' ? '저장 못 함' : saving === 'conflict' ? '저장 멈춤' : '저장하는 중…'}
        </span>
        {saving === 'bad' && (
          <button type="button" className={css.btn} onClick={() => void save()}>
            다시 저장
          </button>
        )}
        {back && back.wipe && !running && !(msg && msg.back) && (
          <button type="button" className={css.btn} onClick={() => void undoAi()}>
            비우기 되돌리기
          </button>
        )}
        {(!isBlank(draft) || typed) && !running && saving !== 'conflict' && (
          <button type="button" className={`${css.btn} ${css.wipe}`} onClick={() => void wipe()}>
            🗑️ 모두 비우고 새로 시작하기
          </button>
        )}
      </div>
      <Guide id="ttMake" />
      <div ref={top} />
      {saving === 'conflict' && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 12 } }} actions={<DefaultButton text="다시 불러오기" onClick={() => void load()} />}>
          다른 창이나 기기에서 이 초안을 먼저 고쳤습니다. 그쪽 내용을 덮지 않으려고 저장을 멈췄습니다. 다시 불러오면 이 화면에서 마지막에 고친 것은 사라집니다.
        </MessageBar>
      )}
      {msg && (
        <MessageBar
          messageBarType={msg.type}
          isMultiline
          styles={{ root: { marginBottom: 12 }, innerText: { wordBreak: 'keep-all' } }}
          onDismiss={() => setMsg(undefined)}
          dismissButtonAriaLabel="닫기"
          actions={msg.back && back ? <DefaultButton text="바로 앞으로 되돌리기" onClick={() => void undoAi()} /> : undefined}
        >
          {msg.text}
          {msg.more && msg.more.length > 0 && (
            <ul className={css.list}>
              {msg.more.map((x) => (
                <li key={x}>{x}</li>
              ))}
            </ul>
          )}
        </MessageBar>
      )}
      <div className={css.steps} role="group" aria-label="시간표 짜는 순서">
        {STEPS.map((s, i) => (
          <button key={s} type="button" className={`${css.step} ${step === i ? css.stepOn : done[i] ? css.stepOk : ''}`} aria-current={step === i ? 'step' : undefined} disabled={!!running && i !== step} onClick={() => go(i)}>
            <i aria-hidden="true">{done[i] && step !== i ? '✓' : i + 1}</i>
            {s}
          </button>
        ))}
      </div>
      {step === 0 && <TtHours key={`${fresh}-${open ? open.n : 0}`} open={open && open.t} draft={draft} change={change} graph={props.graph} config={props.config} data={props.data} ask={ask} tell={tell} ai={fill} applyAi={applyFill} era={() => era.current} />}
      {step === 1 && <TtRules draft={draft} change={change} ask={ask} />}
      {step === 2 && (
        <TtPlanStep
          draft={draft}
          running={running}
          start={() => void start()}
          stop={stop}
          toHours={(t) => {
            setOpen({ t, n: Date.now() });
            setStep(0);
          }}
        />
      )}
      {step === 3 &&
        (draft.plan ? (
          <TtFix
            draft={draft}
            plan={draft.plan}
            title={title}
            tell={tell}
            toPlan={() => go(2)}
            was={back && back.fix && !running ? back.was : undefined}
            busy={!!running}
            ai={
              <TtAiFix
                graph={props.graph}
                config={props.config}
                data={props.data}
                ai={fix}
                ask={ask}
                apply={applyFix}
                running={running}
                stop={stop}
                back={back && back.fix ? () => void undoAi() : undefined}
                note={note && note.at === draft ? note : undefined}
                clearNote={() => setNote(undefined)}
              />
            }
            setPlan={(p) => {
              if (running) return;
              setUndo([draft.plan!].concat(undo).slice(0, UNDO_MAX));
              change((d) => ({ ...d, plan: p }));
            }}
            undo={
              undo.length
                ? () => {
                    const back = undo[0];
                    setUndo(undo.slice(1));
                    change((d) => ({ ...d, plan: back }));
                  }
                : undefined
            }
          />
        ) : (
          <div className={css.card}>
            <p>아직 짠 시간표가 없습니다.</p>
            <button type="button" className={`${css.btn} ${css.pri}`} onClick={() => go(2)}>
              3. 자동으로 짜기로 가기
            </button>
          </div>
        ))}
      {!running && (
        <div className={css.foot}>
          {step > 0 ? (
            <button type="button" className={css.btn} onClick={() => go(step - 1)}>
              ← {STEPS[step - 1]}
            </button>
          ) : (
            <span className={css.muted}>저절로 내 원드라이브에 저장됩니다. 지금 쓰는 시간표는 바뀌지 않습니다.</span>
          )}
          {step < 3 && (
            <button type="button" className={`${css.btn} ${css.go} ${css.push}`} disabled={step === 0 ? !draft.jobs.length : step === 2 && !draft.plan} onClick={() => go(step + 1)}>
              다음: {STEPS[step + 1]} →
            </button>
          )}
        </div>
      )}
    </div>
  );
}
