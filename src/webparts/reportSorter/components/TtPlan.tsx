import * as React from 'react';
import css from './TtMake.module.scss';
import { DAYS } from '../services/schedule';
import { ITtDraft, ITtPlan, allSlots, auditPlan, blockAt, clsKey, clsName, draftSum, fixedAt, gradesOf, isJoin, jobMap, precheck, roomNo, missName, seatShort, slotOf, slotsWith, teacherSeats, teachersOf, whyMissed } from '../services/ttMake';
import { IWeekCell, Seg, Week } from './TtParts';

type View = 'tAll' | 'cAll' | 't' | 'c';
export interface ITtRunning {
  ratio: number;
  miss: number;
  stopping?: boolean;
}

/** 반 하나의 칸 */
export function classCellView(d: ITtDraft, plan: ITtPlan, g: number, c: number, s: string): IWeekCell & { t?: string; tag?: string } {
  const f = fixedAt(d, g, s);
  if (f) return { tone: css.wOff, body: f.name };
  const b = blockAt(plan, g, s);
  if (b) return { tone: css.wBlk, body: <><b>선택 {b}</b><span>{g}학년 함께</span></> };
  const j = jobMap(d)[(plan.cells[clsKey(g, c)] || {})[s]];
  const tag = j ? [isJoin(j) ? '합반' : '', slotsWith(d, plan, g, c, s).length > 1 ? '이어서' : ''].filter((x) => !!x).join(' · ') : '';
  return j ? { body: <><b>{j.sub}</b><span>{j.t}</span></>, t: j.t, tag } : { body: <span>빈 시간</span> };
}

export function AllTable(props: { draft: ITtDraft; plan: ITtPlan; by: 't' | 'c' }): React.ReactElement {
  const { draft, plan, by } = props;
  const slots = React.useMemo(() => allSlots(draft), [draft]);
  const seats = React.useMemo(() => teacherSeats(draft, plan), [draft, plan]);
  const jm = React.useMemo(() => jobMap(draft), [draft]);
  const edge = (s: string): string => (slotOf(s).p === 1 ? css.dayEdge : '');
  const cls: { g: number; c: number }[] = [];
  gradesOf(draft).forEach((g) => {
    for (let c = 1; c <= draft.classes[g]; c++) cls.push({ g, c });
  });
  return (
    <div className={`${css.scroll} ${css.tall}`} tabIndex={0} role="region" aria-label={by === 't' ? '선생님 전체 시간표' : '반 전체 시간표'}>
      <table className={css.all}>
        <thead>
          <tr>
            <th rowSpan={2}>{by === 't' ? '선생님' : '반'}</th>
            {DAYS.map((d, q) => draft.periods[q] > 0 && (
              <th key={d} colSpan={draft.periods[q]} className={css.dayEdge}>
                {d}
              </th>
            ))}
          </tr>
          <tr>
            {slots.map((s) => (
              <th key={s} className={edge(s)}>
                {slotOf(s).p}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {by === 't'
            ? teachersOf(draft).map((t) => {
                const gs = draft.jobs.filter((j) => j.t === t).map((j) => j.g);
                return (
                  <tr key={t}>
                    <th scope="row">{t}</th>
                    {slots.map((s) => {
                      const x = ((seats[t] || {})[s] || [])[0];
                      const no = (draft.no[t] || []).indexOf(s) >= 0;
                      const fix = !x && gs.length > 0 && gs.every((g) => !!fixedAt(draft, g, s));
                      return (
                        <td key={s} className={`${edge(s)} ${x && x.b ? css.tBlk : no ? css.tNo : fix ? css.tFix : ''}`} title={x && x.b ? `${x.job.g}학년 선택 ${x.b}` : x && x.cs ? missName(x.job, x.c!) : undefined}>
                          {x ? (
                            <>
                              {/* 합반 '301·302'는 좁은 칸에서 번호 가운데가 아니라 점 뒤에서 줄이 바뀌게 */}
                              <b>
                                {seatShort(x).split('·').map((r, i, l) => (
                                  <span key={r} style={{ display: 'inline-block', whiteSpace: 'nowrap' }}>
                                    {r}
                                    {i < l.length - 1 ? '·' : ''}
                                  </span>
                                ))}
                              </b>
                              {x.job.sub}
                            </>
                          ) : no ? (
                            '✕'
                          ) : null}
                        </td>
                      );
                    })}
                  </tr>
                );
              })
            : cls.map(({ g, c }) => (
                <tr key={clsKey(g, c)}>
                  <th scope="row">{roomNo(g, c)}</th>
                  {slots.map((s) => {
                    const f = fixedAt(draft, g, s);
                    const b = blockAt(plan, g, s);
                    const j = jm[(plan.cells[clsKey(g, c)] || {})[s]];
                    return (
                      <td key={s} className={`${edge(s)} ${f ? css.tFix : b ? css.tBlk : ''}`}>
                        {f ? (
                          f.name
                        ) : b ? (
                          <b>{b}</b>
                        ) : j ? (
                          <>
                            <b>{j.sub}</b>
                            {j.t}
                          </>
                        ) : null}
                      </td>
                    );
                  })}
                </tr>
              ))}
        </tbody>
      </table>
    </div>
  );
}

/** 선생님 한 분의 칸 */
export function TeacherWeek(props: { draft: ITtDraft; plan: ITtPlan; t: string; small?: boolean; mark?: string[] }): React.ReactElement {
  const { draft, plan, t } = props;
  const seats = teacherSeats(draft, plan)[t] || {};
  return (
    <Week
      draft={draft}
      size={props.small ? 'small' : undefined}
      cell={(s) => {
        const x = (seats[s] || [])[0];
        const no = (draft.no[t] || []).indexOf(s) >= 0;
        return {
          tone: `${x && x.b ? css.wBlk : no && !x ? css.wNo : ''} ${props.mark && props.mark.indexOf(s) >= 0 ? css.wPick : ''}`,
          body: x ? (
            <>
              <b>{props.small && x.cs && x.cs.length > 1 ? `${roomNo(x.job.g, x.c!)}+` : seatShort(x)}</b>
              {!props.small && <span>{x.b ? `${x.job.sub} (${x.b})` : x.job.sub}</span>}
            </>
          ) : no ? (
            '✕'
          ) : null
        };
      }}
    />
  );
}

export function TtPlanStep(props: {
  draft: ITtDraft;
  running?: ITtRunning;
  start: () => void;
  stop: () => void;
  /** 이 선생님의 시수를 고치러 가기 */
  toHours: (t: string) => void;
}): React.ReactElement {
  const { draft, running } = props;
  const plan = draft.plan;
  const [view, setView] = React.useState<View>('tAll');
  const teachers = React.useMemo(() => teachersOf(draft), [draft]);
  const [t, setT] = React.useState('');
  const who = teachers.indexOf(t) >= 0 ? t : teachers[0];
  const classes = gradesOf(draft).reduce((l: string[], g) => l.concat(Array.from({ length: draft.classes[g] }, (_, i) => clsKey(g, i + 1))), []);
  const [ck, setCk] = React.useState('');
  const cls = classes.indexOf(ck) >= 0 ? ck : classes[0];
  const problems = React.useMemo(() => precheck(draft), [draft]);
  const audit = React.useMemo(() => (plan ? auditPlan(draft, plan) : undefined), [draft, plan]);
  const stale = !!plan && plan.sum !== draftSum(draft);
  const missed = plan ? plan.miss.reduce((a, m) => a + m.n, 0) : 0;
  const jm = jobMap(draft);
  const blocked = problems.some((p) => p.stop);

  return (
    <div className={css.stack}>
      {running ? (
        <div className={css.card} role="status">
          <div className={css.line}>
            <h3>짜는 중</h3>
            <span className={css.muted}>짜는 동안 이 화면을 열어 두세요. 다른 선생님 화면에서는 돌지 않습니다.</span>
            <button type="button" className={`${css.btn} ${css.push}`} disabled={running.stopping} onClick={props.stop}>
              ■ 멈추기
            </button>
          </div>
          <div className={css.prog}>
            <i style={{ width: `${Math.max(3, Math.round(running.ratio * 100))}%` }} />
          </div>
          <p className={css.muted} style={{ marginBottom: 0 }}>
            {running.miss < 0 ? '준비하고 있습니다.' : running.miss ? `지금까지 못 넣은 수업 ${running.miss}시간. 멈추면 여기까지의 결과를 씁니다.` : '수업을 다 넣었습니다. 지킬 것에 더 맞게 다듬고 있습니다. 멈추면 여기까지의 결과를 씁니다.'}
          </p>
        </div>
      ) : (
        <>
          {problems.length > 0 && (
            <div className={`${css.card} ${css.warn}`}>
              <h3>{blocked ? '먼저 고쳐야 짤 수 있습니다' : '이대로 짜면 다 들어가지 않습니다'}</h3>
              <ul className={css.list}>
                {problems.slice(0, 6).map((p, i) => (
                  <li key={i}>
                    {p.text}{' '}
                    {p.t && (
                      <button type="button" className={css.text} onClick={() => props.toHours(p.t!)}>
                        시수 고치기
                      </button>
                    )}
                  </li>
                ))}
              </ul>
              {problems.length > 6 && <p className={css.muted}>외 {problems.length - 6}가지</p>}
            </div>
          )}
          {!plan && (
            <div className={css.card}>
              <div className={css.line}>
                <span>
                  <h3>시수와 조건에 맞춰 시간표를 짭니다</h3>
                  <span className={css.muted}>30초쯤 걸립니다. 지금 쓰는 시간표는 바뀌지 않습니다.</span>
                </span>
                <button type="button" className={`${css.btn} ${css.pri} ${css.push}`} disabled={blocked} onClick={props.start}>
                  🧩 시간표 짜기
                </button>
              </div>
            </div>
          )}
        </>
      )}
      {plan && audit && !running && (
        <>
          <div className={`${css.card} ${stale || audit.clash.length || audit.no.length || audit.cls.length ? css.warn : css.good}`}>
            <div className={css.line}>
              <span className={css.big}>
                {stale || audit.clash.length + audit.no.length ? '⚠️' : '✅'} {audit.total}시간 가운데 {audit.placed}시간을 넣었습니다
              </span>
              <button type="button" className={`${css.btn} ${css.push} ${stale ? css.pri : ''}`} disabled={blocked} onClick={props.start}>
                🎲 다시 짜기
              </button>
            </div>
            <span>
              겹치는 선생님 {audit.clash.map((x) => x.split(' ')[0]).filter((x, i, l) => l.indexOf(x) === i).length}명 · 못 하는 시간에 들어간 수업 {audit.no.length}개
              {plan.edited ? ` · 손으로 ${plan.edited}번 고침` : ''}
            </span>
            {stale && <p style={{ margin: '6px 0 0' }}>짠 뒤에 시수나 조건이 바뀌었습니다. 다시 짜면 맞춰집니다.</p>}
            {!stale && audit.clash.length + audit.no.length > 0 && (
              <p style={{ margin: '6px 0 0' }}>
                끝까지 짜지 않아 선택과목 묶음이 겹쳤습니다. 다시 짜 주세요. {audit.clash.concat(audit.no).slice(0, 3).join(' / ')}
              </p>
            )}
          </div>
          {audit.rule.length > 0 && (
            <div className={css.card}>
              <details>
                <summary>
                  <b>지킬 것에 안 맞는 곳 {audit.rule.length}군데</b> <span className={css.muted}>겹치지는 않습니다. 다시 짜거나 4에서 바꿀 수 있습니다.</span>
                </summary>
                <ul className={css.list}>
                  {audit.rule.map((x) => (
                    <li key={x}>{x}</li>
                  ))}
                </ul>
              </details>
            </div>
          )}
          {missed > 0 && (
            <div className={`${css.card} ${css.warn}`}>
              <h3>못 넣은 수업 {missed}시간</h3>
              {plan.miss.map(
                (m) =>
                  jm[m.job] && (
                    <div key={`${m.job}|${m.c}`} className={css.line} style={{ marginTop: 10 }}>
                      <span style={{ flex: 1, minWidth: 220 }}>
                        <b>
                          {missName(jm[m.job], m.c)} {jm[m.job].sub}
                        </b>{' '}
                        {jm[m.job].t} 선생님 {m.n > 1 ? `${m.n}시간` : ''}
                        <br />
                        <span className={css.muted}>{whyMissed(draft, plan, m)}</span>
                      </span>
                      <button type="button" className={css.btn} onClick={() => props.toHours(jm[m.job].t)}>
                        시수 고치기
                      </button>
                    </div>
                  )
              )}
            </div>
          )}
          <div className={css.card}>
            <div className={css.line} style={{ marginBottom: 12 }}>
              <h3>짠 시간표</h3>
              {view === 't' && (
                <select aria-label="선생님" value={who} onChange={(e) => setT(e.target.value)}>
                  {teachers.map((x) => (
                    <option key={x} value={x}>
                      {x} 선생님
                    </option>
                  ))}
                </select>
              )}
              {view === 'c' && (
                <select aria-label="반" value={cls} onChange={(e) => setCk(e.target.value)}>
                  {classes.map((x) => (
                    <option key={x} value={x}>
                      {clsName(Number(x.split('-')[0]), Number(x.split('-')[1]))}
                    </option>
                  ))}
                </select>
              )}
              <span className={`${css.push} ${css.scroll}`}>
                <Seg
                  items={[
                    { key: 'tAll' as View, text: '선생님 전체' },
                    { key: 'cAll' as View, text: '반 전체' },
                    { key: 't' as View, text: '선생님 한 분' },
                    { key: 'c' as View, text: '한 반' }
                  ]}
                  value={view}
                  onChange={setView}
                />
              </span>
            </div>
            {view === 'tAll' || view === 'cAll' ? (
              <AllTable draft={draft} plan={plan} by={view === 'tAll' ? 't' : 'c'} />
            ) : view === 't' ? (
              <TeacherWeek draft={draft} plan={plan} t={who} />
            ) : (
              <Week draft={draft} cell={(s) => classCellView(draft, plan, Number(cls.split('-')[0]), Number(cls.split('-')[1]), s)} />
            )}
            <p className={css.muted} style={{ marginBottom: 0 }}>
              색칠한 칸은 선택과목 묶음, ✕는 못 하는 시간입니다. 표는 옆으로 밀어 볼 수 있습니다.
            </p>
          </div>
        </>
      )}
    </div>
  );
}
