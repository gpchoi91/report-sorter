import * as React from 'react';
import { MessageBarType } from '@fluentui/react';
import css from './TtMake.module.scss';
import { friendlyError } from '../services/graph';
import { saveBlob } from '../services/download';
import { buildPlanBook } from '../services/ttBook';
import { ITtDraft, ITtMove, ITtPick, ITtPlan, allSlots, auditPlan, blockAt, checkMove, clsKey, clsName, draftSum, fixedAt, gradesOf, isJoin, jobMap, missName, movedCells, seatShort, slotName, slotsText, slotsWith, teacherSeats, teachersOf } from '../services/ttMake';
import { Seg, Week } from './TtParts';
import { TeacherWeek, classCellView } from './TtPlan';

export function TtFix(props: {
  draft: ITtDraft;
  plan: ITtPlan;
  setPlan: (p: ITtPlan) => void;
  undo?: () => void;
  toPlan: () => void;
  title: string;
  tell: (text: string, type?: MessageBarType) => void;
  /** 말로 고치기 앞의 시간표: 그때와 달라진 칸을 초록으로 */
  was?: ITtDraft;
  /** 다시 짜는 중 */
  busy?: boolean;
  /** 말로 고치기 칸 */
  ai?: React.ReactNode;
}): React.ReactElement {
  const { draft, plan } = props;
  const [by, setBy] = React.useState<'c' | 't'>('c');
  const classes = gradesOf(draft).reduce((l: string[], g) => l.concat(Array.from({ length: draft.classes[g] }, (_, i) => clsKey(g, i + 1))), []);
  const teachers = React.useMemo(() => teachersOf(draft), [draft]);
  const [ck, setCk] = React.useState(classes[0] || '');
  const [tn, setTn] = React.useState(teachers[0] || '');
  const cls = classes.indexOf(ck) >= 0 ? ck : classes[0] || '1-1';
  const [cg, cc] = cls.split('-').map(Number);
  const who = teachers.indexOf(tn) >= 0 ? tn : teachers[0] || '';
  const [pick, setPick] = React.useState<ITtPick | undefined>();
  const [to, setTo] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const jm = React.useMemo(() => jobMap(draft), [draft]);
  const seats = React.useMemo(() => teacherSeats(draft, plan), [draft, plan]);
  const audit = React.useMemo(() => auditPlan(draft, plan), [draft, plan]);
  const stale = plan.sum !== draftSum(draft);
  /** 시수가 바뀌어 짠 결과와 반·수업이 어긋남: 고치지 못하게 하고 다시 짜기로 */
  const broken = !props.busy && stale && (audit.cls.length > 0 || audit.count.length > 0);

  const clear = (): void => {
    setPick(undefined);
    setTo(undefined);
  };
  /** 고른 수업을 옮길 수 있는 칸들(고를 때 한 번 센다) */
  const moves = React.useMemo(() => {
    const out: { [s: string]: ITtMove } = {};
    if (pick) allSlots(draft).forEach((s) => s !== pick.slot && (out[s] = checkMove(draft, plan, pick, s, audit)));
    return out;
  }, [pick, draft, plan]);
  const jobAt = (g: number, c: number, s: string): string | undefined => (plan.cells[clsKey(g, c)] || {})[s];
  const textAt = (g: number, c: number, s: string): string => {
    const b = blockAt(plan, g, s);
    const j = jm[jobAt(g, c, s) || ''];
    return b ? `${g}학년 선택과목 ${b}` : j ? `${j.sub} ${j.t}` : '빈 시간';
  };
  /** 고른 칸들(이어서 하는 수업이면 두 칸)과 옮겨 갈 칸들 */
  const from = pick && pick.slot ? slotsWith(draft, plan, pick.g, pick.c, pick.slot) : [];
  const goal = (to && moves[to] && moves[to].at) || (to ? [to] : []);
  const textsAt = (g: number, c: number, l: string[]): string => l.map((s) => textAt(g, c, s)).filter((x, i, a) => a.indexOf(x) === i).join(', ');
  const picked = pick && jm[pick.miss || jobAt(pick.g, pick.c, pick.slot || '') || ''];
  const pickedBlk = pick && pick.slot ? blockAt(plan, pick.g, pick.slot) : undefined;
  const apply = (s: string): void => {
    if (moves[s] && moves[s].plan) props.setPlan(moves[s].plan!);
    clear();
  };
  const choose = (p: ITtPick): void => {
    setTo(undefined);
    setPick(pick && pick.g === p.g && pick.c === p.c && pick.slot === p.slot && pick.miss === p.miss ? undefined : p);
  };
  const target = (s: string): void => {
    if (moves[s] && moves[s].kind !== 'no') setTo(s);
  };
  /** 말로 고친 뒤 그 반의 그 칸이 달라졌는가 */
  const green = React.useMemo(() => (props.was ? movedCells(props.was, { ...draft, plan }) : {}), [props.was, draft, plan]);
  /** 선생님마다 바뀐 칸 수 */
  const greenOf = React.useMemo(() => {
    const out: { [t: string]: number } = {};
    Object.keys(seats).forEach((t) => (out[t] = Object.keys(seats[t]).filter((s) => seats[t][s].some((x) => green[`${clsKey(x.job.g, x.c || 1)}|${s}`])).length));
    return out;
  }, [seats, green]);
  const greenIn = (k: string): number => Object.keys(green).filter((x) => x.indexOf(`${k}|`) === 0).length;
  const isNew = (g: number, c: number, s: string): boolean => !!green[`${clsKey(g, c)}|${s}`];
  const tone = (s: string): string => {
    if (!pick) return '';
    if (from.indexOf(s) >= 0) return css.wPick;
    const m = moves[s];
    if (!m) return '';
    return `${m.kind === 'ok' ? css.wGood : m.kind === 'warn' ? css.wWarn : css.wBad} ${goal.indexOf(s) >= 0 ? css.wTo : ''}`;
  };
  const why = (s: string): React.ReactNode => {
    const m = pick && from.indexOf(s) < 0 ? moves[s] : undefined;
    return m ? <small>{m.kind === 'ok' ? (m.also && m.also.length ? `다른 ${m.also.length}개 반도 함께` : '바꿀 수 있음') : m.why}</small> : null;
  };

  const cell = (s: string): ReturnType<typeof classCellView> => {
    if (by === 'c') {
      const v = classCellView(draft, plan, cg, cc, s);
      if (fixedAt(draft, cg, s)) return v;
      const mine = !!pick && pick.g === cg && pick.c === cc;
      const has = !!blockAt(plan, cg, s) || !!jobAt(cg, cc, s);
      const kind = mine && moves[s] ? moves[s].kind : undefined;
      const go = !!kind && kind !== 'no';
      return {
        tone: `${v.tone || ''} ${mine ? tone(s) : !pick && isNew(cg, cc, s) ? css.wNew : ''}`,
        body: <>{v.body}{mine ? why(s) : v.tag ? <small>{v.tag}</small> : null}</>,
        label: `${slotName(s)} ${textAt(cg, cc, s)}`,
        pressed: mine && pick!.slot === s,
        // 옮길 칸이면 자리로, 아니면 새로 고르기
        onClick: go ? () => target(s) : has ? () => choose({ g: cg, c: cc, slot: s }) : mine ? clear : undefined,
        onDrag: has ? () => (setPick({ g: cg, c: cc, slot: s }), setTo(undefined)) : undefined,
        onDrop: go ? () => (kind === 'ok' && !(moves[s].also || []).length ? apply(s) : target(s)) : undefined
      };
    }
    const x = ((seats[who] || {})[s] || [])[0];
    const no = (draft.no[who] || []).indexOf(s) >= 0;
    const mine = !!pick;
    const kind = moves[s] && moves[s].kind;
    const go = mine && !!kind && kind !== 'no';
    const slotPick: ITtPick | undefined = x ? { g: x.job.g, c: x.c || 1, slot: s } : undefined;
    return {
      tone: `${x && x.b ? css.wBlk : no && !x ? css.wNo : ''} ${mine ? tone(s) : x && isNew(x.job.g, x.c || 1, s) ? css.wNew : ''}`,
      body: (
        <>
          {x ? (
            <>
              <b>{seatShort(x)}</b>
              <span>{x.b ? `${x.job.sub} (${x.b})` : x.job.sub}</span>
            </>
          ) : no ? (
            '✕'
          ) : null}
          {go && pick && !x && <span>{textAt(pick.g, pick.c, s)}</span>}
          {mine && why(s)}
        </>
      ),
      label: `${slotName(s)} ${x ? `${seatShort(x)} ${x.job.sub}` : no ? '못 함' : '빈 시간'}`,
      pressed: mine && pick!.slot === s,
      onClick: go ? () => target(s) : slotPick ? () => choose(slotPick) : mine ? clear : undefined,
      onDrag: slotPick ? () => (setPick(slotPick), setTo(undefined)) : undefined,
      onDrop: go ? () => (kind === 'ok' && !(moves[s].also || []).length ? apply(s) : target(s)) : undefined
    };
  };

  const download = async (): Promise<void> => {
    setBusy(true);
    try {
      saveBlob(new Blob([await buildPlanBook(draft, plan, props.title)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), `${props.title}.xlsx`);
    } catch (e) {
      props.tell(`엑셀을 만들지 못했습니다: ${friendlyError(e)}`, MessageBarType.error);
    } finally {
      setBusy(false);
    }
  };

  if (broken)
    return (
      <div className={`${css.card} ${css.warn}`}>
        <h3>짠 뒤에 시수나 반이 바뀌었습니다</h3>
        <p>지금 시수에 맞춰 다시 짠 다음 고칠 수 있습니다.</p>
        <button type="button" className={`${css.btn} ${css.pri}`} onClick={props.toPlan}>
          3. 자동으로 짜기로 가기
        </button>
      </div>
    );

  const missHere = plan.miss.filter((m) => jm[m.job] && (by === 'c' ? jm[m.job].g === cg && (m.c === cc || (isJoin(jm[m.job]) && jm[m.job].cls.indexOf(cc) >= 0)) : jm[m.job].t === who));
  return (
    <div className={`${css.cols} ${css.colsFix}`}>
      <div className={`${css.card} ${props.busy ? css.wait : ''}`} aria-busy={props.busy}>
        <div className={css.line} style={{ marginBottom: 12 }}>
          {by === 'c' ? (
            <select aria-label="반" value={cls} style={{ fontWeight: 700 }} onChange={(e) => (setCk(e.target.value), clear())}>
              {classes.map((x) => (
                <option key={x} value={x}>
                  {clsName(Number(x.split('-')[0]), Number(x.split('-')[1]))}
                  {greenIn(x) ? ` · ${greenIn(x)}칸 바뀜` : ''}
                </option>
              ))}
            </select>
          ) : (
            <select aria-label="선생님" value={who} style={{ fontWeight: 700 }} onChange={(e) => (setTn(e.target.value), clear())}>
              {teachers.map((x) => (
                <option key={x} value={x}>
                  {x} 선생님
                  {greenOf[x] ? ` · ${greenOf[x]}칸 바뀜` : ''}
                </option>
              ))}
            </select>
          )}
          <span className={css.muted}>{Object.keys(green).length > 0 && !pick ? (by === 'c' && !greenIn(cls) ? '이 반은 바뀌지 않았습니다. 바뀐 반은 목록에 칸 수가 적혀 있습니다.' : by === 't' && !greenOf[who] ? '이 선생님은 바뀌지 않았습니다. 바뀐 분은 목록에 칸 수가 적혀 있습니다.' : '초록 칸이 이번에 바뀐 수업입니다.') : '옮길 수업을 누르면 바꿀 수 있는 칸이 초록으로 나옵니다.'}</span>
          <span className={css.push}>
            <Seg
              items={[
                { key: 'c', text: '반' },
                { key: 't', text: '선생님' }
              ]}
              value={by}
              onChange={(k) => (setBy(k), clear())}
            />
          </span>
        </div>
        {missHere.length > 0 && (
          <div className={css.line} style={{ marginBottom: 12 }}>
            <b>못 넣은 수업</b>
            {missHere.map((m) => {
              const p = { g: jm[m.job].g, c: m.c, miss: m.job };
              const on = !!pick && pick.miss === m.job && pick.c === m.c;
              return (
                <button key={`${m.job}|${m.c}`} type="button" className={`${css.btn} ${on ? css.wPick : ''}`} aria-pressed={on} onClick={() => (setCk(clsKey(p.g, p.c)), choose(p))}>
                  {by === 't' || isJoin(jm[m.job]) ? `${missName(jm[m.job], p.c)} ` : ''}
                  {jm[m.job].sub} {by === 'c' ? jm[m.job].t : ''} {m.n > 1 ? `${m.n}시간` : ''}
                </button>
              );
            })}
          </div>
        )}
        <Week draft={draft} size="big" cell={cell} />
        <p className={css.muted} style={{ marginBottom: 0 }}>
          초록 칸으로 끌어다 놓아도 됩니다. 노란 칸은 바꿀 수 있지만 지킬 것에 안 맞는 칸이고, 분홍 칸에는 못 바꾸는 까닭이 나옵니다.
        </p>
      </div>
      <div className={css.side}>
        {pick && (
          <div className={`${css.card} ${css.cardPick}`} role="status">
            <h3>{pick.miss ? '넣기' : '서로 바꾸기'}</h3>
            <p style={{ margin: '8px 0 4px' }}>
              <b>{pick.slot ? slotsText(draft, from) : '못 넣은 수업'}</b> {pick.miss ? `${picked ? `${missName(picked, pick.c)} ${picked.sub} ${picked.t}` : ''}` : textsAt(pick.g, pick.c, from)}
            </p>
            {to ? (
              <p style={{ margin: '4px 0' }}>
                <b>{slotsText(draft, goal)}</b> {textsAt(pick.g, pick.c, goal)}
              </p>
            ) : (
              <p className={css.muted}>옮길 칸을 누르세요.</p>
            )}
            {pickedBlk && <p className={css.muted}>선택과목 묶음은 {pick.g}학년 모든 반이 함께 움직입니다.</p>}
            {to && moves[to] && (moves[to].also || []).length > 0 && (
              <div className={css.muted}>
                선생님이 겹치지 않게 다른 반도 같은 시간을 함께 바꿉니다. 합반은 늘 함께 움직입니다.
                <ul className={css.list}>
                  {moves[to].also!.map((k) => {
                    const [g, c] = k.split('-').map(Number);
                    return (
                      <li key={k}>
                        {clsName(g, c)}: {textsAt(g, c, from)} ↔ {textsAt(g, c, goal)}
                      </li>
                    );
                  })}
                </ul>
              </div>
            )}
            {to && moves[to] && moves[to].kind === 'warn' && <p style={{ color: 'var(--rs-warn)', margin: '4px 0' }}>지킬 것에 안 맞습니다: {moves[to].why}</p>}
            <div className={css.line} style={{ marginTop: 10 }}>
              <button type="button" className={`${css.btn} ${css.pri}`} disabled={!to} onClick={() => to && apply(to)}>
                {pick.miss ? '넣기' : '바꾸기'}
              </button>
              <button type="button" className={css.btn} onClick={clear}>
                취소
              </button>
            </div>
          </div>
        )}
        {picked && (
          <div className={css.card}>
            <h3 style={{ marginBottom: 10 }}>{picked.t} 선생님 한 주</h3>
            <TeacherWeek draft={draft} plan={plan} t={picked.t} small mark={from} />
          </div>
        )}
        {!pick && props.ai}
        <div className={css.card}>
          <h3>다 고쳤으면</h3>
          <p style={{ margin: '8px 0 4px' }}>
            겹치는 수업{' '}
            <span className={audit.clash.length ? css.badTag : css.okTag}>{audit.clash.length ? `${audit.clash.length}개` : '0개 ✓'}</span>
          </p>
          {stale && !props.busy && <p style={{ color: 'var(--rs-warn)' }}>짠 뒤에 조건이 바뀌었습니다. 바뀐 조건은 다시 짜야 들어갑니다.</p>}
          <button type="button" className={`${css.btn} ${css.go} ${css.wide}`} disabled={busy || props.busy} onClick={() => void download()}>
            {busy ? '만드는 중…' : '📊 엑셀로 받기'}
          </button>
          <button type="button" className={`${css.btn} ${css.wide}`} disabled={!props.undo || props.busy} onClick={() => (clear(), props.undo && props.undo())}>
            바로 앞으로 되돌리기
          </button>
          <p className={css.muted} style={{ marginBottom: 0 }}>
            받은 엑셀은 지금 쓰는 시간표와 같은 모양이라, 새 학기에 바꿔 넣으면 됩니다.
            {plan.miss.length > 0 ? ' 못 넣은 수업은 따로 한 시트에 적힙니다.' : ''}
          </p>
        </div>
      </div>
    </div>
  );
}
