import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { ICaBad, ICaDraft, ICaReport, METHODS, METHOD_NAME, Method, SIDES, SIDE_NAME, Side, byKey, crossTogether, dropPair, jobAlone, rangeText, report, shownName, sideOf } from '../services/classAssign';
import { comparePrompt, plainAnswer } from '../services/caAi';
import { CaChange, SideTag, Win, edge, fine, gapText, point } from './CaParts';
import { ICaAiAll, settingUp } from './CaAiFill';
import { RANK_CSS } from './CaPairs';
import { AiError, AiPick, Busy } from './TtAi';

const ABOUT: { [m in Method]: string } = {
  zig: '성적순으로 첫 반부터 끝 반까지, 다음 줄은 거꾸로 넣습니다.',
  band: '성적을 다섯 구간으로 나눠 구간마다 반에 같은 수씩 넣습니다.',
  auto: '성적과 1·2·3순위를 한꺼번에 놓고 가장 고른 배치를 찾습니다.'
};
const BANDS = ['상위 20%', '20~40%', '40~60%', '60~80%', '하위 20%'];
/** 견줄 쪽. 한 반뿐인 직업반은 나누는 것이 아니라 넣지 않는다 */
const usedSides = (d: ICaDraft): Side[] => SIDES.filter((s) => sideOf(d, s).length > 0 && !jobAlone(d, s));
const apartText = (l: Side[]): string => (l.length > 1 ? `${l.map((s) => SIDE_NAME[s]).join(l.length === 2 ? '과 ' : ', ')}을 따로 나누고, ` : '');
const secOf = (s: Side): string => (s === 'g' ? css.secG : s === 's' ? css.secS : css.secJ);
/** 1순위 칸의 글: 담당자가 고른 예외가 있으면 그 말고 */
const firstText = (x: ICaReport): string => (x.kept[1].n !== x.kept[1].of ? '못 지킴' : x.skips ? `✓ 예외 ${x.skips.length}쌍 말고 지킴` : x.kept[1].of ? '✓ 모두 지킴' : '없음');
const pairs = (x: { n: number; of: number }): string => (x.of ? `${x.of}쌍 중 ${x.n}쌍` : '없음');

export interface ICompare extends ICaAiAll {
  draft: ICaDraft;
  running?: number;
  /** 1순위를 가장 적게 어기는 안을 찾는 중 */
  hunting?: boolean;
  run: () => void;
  stop: () => void;
  stale: boolean;
  choose: (m: Method) => void;
  toTop: () => void;
  next: React.ReactNode;
}
/** 3. 자동으로 나누기: 세 가지 방법을 견주고, 고른 결과를 자세히 본다 */
export function CaCompare(p: ICompare): React.ReactElement {
  const { draft, running } = p;
  const [more, setMore] = React.useState(false);
  if (running !== undefined)
    return (
      <div className={`${tt.card} ${tt.none}`} role="status">
        <b className={tt.big}>{p.hunting ? '1순위를 가장 적게 어기는 안을 찾는 중입니다' : '세 가지 방법으로 나누는 중입니다'}</b>
        <div className={tt.prog} style={{ maxWidth: 420, margin: '16px auto' }}>
          <i style={{ width: `${Math.round(running * 100)}%` }} />
        </div>
        <button type="button" className={tt.btn} onClick={p.stop}>
          그만두기
        </button>
      </div>
    );
  if (!draft.plans || p.stale)
    return (
      <div className={`${tt.card} ${tt.none}`}>
        <b className={tt.big}>{draft.plans ? '학생이나 분리·같은 반을 고쳤습니다. 다시 나눠 주세요.' : '세 가지 방법으로 한꺼번에 나눠 봅니다'}</b>
        <p>{apartText(usedSides(draft))}1·2·3순위는 세 방법 모두 똑같이 지키게 맞춥니다. 몇 초면 됩니다.</p>
        <button type="button" className={`${tt.btn} ${tt.pri}`} style={{ marginTop: 14, minHeight: 46, padding: '8px 28px' }} onClick={p.run}>
          {draft.plans ? '다시 나누기' : '자동으로 나누기'}
        </button>
      </div>
    );
  return more && draft.at ? <Detail {...p} back={() => (setMore(false), p.toTop())} /> : <Three {...p} more={() => (setMore(true), p.toTop())} />;
}

function Three(p: ICompare & { more: () => void }): React.ReactElement {
  const { draft } = p;
  const plans = draft.plans!;
  const r = React.useMemo(() => {
    const at = plans.at;
    return { zig: report(draft, at.zig), band: report(draft, at.band), auto: report(draft, at.auto) } as { [m in Method]: ICaReport };
  }, [draft, plans]);
  const sides = usedSides(draft);
  const cross = crossTogether(draft).length;
  if (!sides.length)
    return (
      <>
        <Extra draft={draft} r={r.auto} />
        <p className={tt.muted}>한 반뿐이라 견줄 것이 없습니다.</p>
        <div className={tt.foot}>
          <span className={tt.push}>{p.next}</span>
        </div>
      </>
    );
  return (
    <>
      <div className={css.head}>
        <h3>세 가지 방법으로 나눠 봤습니다</h3>
        <span className={tt.muted}>{apartText(sides)}1·2·3순위는 똑같이 지키게 맞춥니다.</span>
        <button type="button" className={`${tt.btn} ${tt.push}`} onClick={p.run}>
          🔄 모두 다시 나누기
        </button>
      </div>
      <Extra draft={draft} r={r[draft.method || 'auto']} />
      <div className={css.three}>
        {METHODS.map((m) => {
          const on = draft.method === m;
          const x = r[m];
          return (
            <section key={m} className={`${tt.card} ${css.way} ${on ? css.wayOn : ''}`} aria-label={METHOD_NAME[m]}>
              <div className={css.head}>
                <h3>{METHOD_NAME[m]}</h3>
                {m === 'auto' && <span className={`${tt.aiTag} ${tt.push}`}>추천</span>}
              </div>
              <p>{ABOUT[m]}</p>
              <span className={tt.muted}>반 평균 차이</span>
              <div className={css.gaps}>
                {sides.map((s) => (
                  <span key={s}>
                    <SideTag s={s} />
                    <b>{gapText(draft, x.gap[s])}</b>
                  </span>
                ))}
              </div>
              <dl>
                <div>
                  <dt>1순위 반드시 분리</dt>
                  <dd className={css.okText}>{firstText(x)}</dd>
                </div>
                <div>
                  <dt>2순위 되도록 분리</dt>
                  <dd>{pairs(x.kept[2])}</dd>
                </div>
                <div>
                  <dt>3순위 같은 반</dt>
                  <dd>{pairs(x.kept[3])}</dd>
                </div>
                {x.names && (
                  <div>
                    <dt>이름이 같은 학생</dt>
                    <dd className={x.names.n === x.names.of ? css.okText : undefined}>{x.names.n === x.names.of ? '✓ 모두 다른 반' : pairs(x.names)}</dd>
                  </div>
                )}
                {x.care && (
                  <div>
                    <dt>따로 챙길 학생</dt>
                    <dd>{pairs(x.care)}</dd>
                  </div>
                )}
              </dl>
              <div style={{ marginTop: 'auto', paddingTop: 10 }}>
                <button type="button" aria-pressed={on} className={`${tt.btn} ${tt.wide} ${on ? tt.pri : ''}`} onClick={() => p.choose(m)}>
                  {on ? `✓ 이 결과로 하기${draft.edited ? ' (손으로 고침)' : ''}` : '이 결과로 하기'}
                </button>
              </div>
            </section>
          );
        })}
      </div>
      {cross > 0 && <p className={tt.warnText}>일반반, 과중반처럼 서로 다른 쪽에 걸친 같은 반 묶음 {cross}쌍은 될 수 없어 세지 않았습니다.</p>}
      <div className={tt.card}>
        <b>반마다 견줘 보기</b> <span className={tt.muted}>상위와 하위는 {sides.map((s) => `${SIDE_NAME[s]} 전체`).join(', ')}에서 {sides.length > 1 ? '각각 ' : ''}20% 안에 드는 학생 수입니다.</span>
        <div className={tt.scroll} style={{ marginTop: 10 }}>
          <table className={css.wide}>
            <thead>
              <tr>
                <th rowSpan={2}>반</th>
                {METHODS.map((m) => (
                  <th key={m} colSpan={5} className={`${css.edge} ${draft.method === m ? css.on : ''}`}>
                    {METHOD_NAME[m]}
                  </th>
                ))}
              </tr>
              <tr>
                {METHODS.map((m) =>
                  ['평균', '최고', '최저', '상위', '하위'].map((t, i) => (
                    <th key={`${m}${t}`} className={i ? '' : css.edge} style={{ position: 'static' }}>
                      {t}
                    </th>
                  ))
                )}
              </tr>
            </thead>
            <tbody>
              {sides.map((s) => (
                <React.Fragment key={s}>
                  <tr>
                    <td colSpan={16} className={secOf(s)}>
                      <SideTag s={s} /> <span className={tt.muted}>{rangeText(draft, s)}끼리 견줌</span>
                    </td>
                  </tr>
                  {r.auto.rows
                    .filter((x) => x.side === s)
                    .map((row) => (
                      <tr key={row.c}>
                        <td>{row.c}반</td>
                        {METHODS.map((m) => {
                          const x = r[m].rows.filter((q) => q.c === row.c && q.side === s)[0];
                          return (
                            <React.Fragment key={m}>
                              <td className={css.edge}>
                                <b>{point(x.mean, fine(draft))}</b>
                              </td>
                              <td>{edge(draft, x.best)}</td>
                              <td>{edge(draft, x.worst)}</td>
                              <td>{x.bands[0]}</td>
                              <td>{x.bands[4]}</td>
                            </React.Fragment>
                          );
                        })}
                      </tr>
                    ))}
                  <tr className={css.diff}>
                    <td>차이</td>
                    {METHODS.map((m) => (
                      <td key={m} colSpan={5} className={css.edge} style={{ textAlign: 'left', paddingLeft: 18 }}>
                        {r[m].gap[s] === undefined ? '-' : gapText(draft, r[m].gap[s])}
                      </td>
                    ))}
                  </tr>
                </React.Fragment>
              ))}
            </tbody>
          </table>
        </div>
      </div>
      <Better {...p} r={r} />
      <div className={tt.foot}>
        <button type="button" className={tt.btn} disabled={!draft.at} onClick={p.more}>
          고른 결과 자세히 보기
        </button>
        <span className={tt.push}>{p.next}</span>
      </div>
    </>
  );
}

/** 견주기에 넣지 않은 것: 담당자가 고른 1순위 예외와, 한 반뿐인 직업반 */
function Extra({ draft, r }: { draft: ICaDraft; r: ICaReport }): React.ReactElement | null {
  const m = byKey(draft);
  const at = draft.at || {};
  const name = (k: string): string => shownName(draft, m[k]);
  const job = jobAlone(draft, 'j') ? sideOf(draft, 'j').length : 0;
  if (!r.skips && !job) return null;
  return (
    <div className={css.extra}>
      {r.skips && (
        <p className={tt.noteWarn} style={{ margin: 0 }}>
          <b>1순위 예외로 고르신 쌍:</b> {r.skips.map((x) => `${name(x.a)}, ${name(x.b)} (${at[x.a] === at[x.b] ? `같은 ${at[x.a]}반` : '다른 반이 됨'})`).join(' / ')}. 나머지 1순위는 모두 지켰습니다.
        </p>
      )}
      {job > 0 && (
        <p className={css.info} style={{ margin: 0 }}>
          <SideTag s="j" /> {job}명은 새 {rangeText(draft, 'j')}에 따로 넣었습니다.{usedSides(draft).length > 0 ? ' 아래 견주기에는 넣지 않았습니다.' : ''}
        </p>
      )}
    </div>
  );
}

/** 어느 결과가 나을지 묻기: 반 평균, 학생 수, 지킨 쌍의 수만 보낸다 */
function Better(p: ICompare & { r: { [m in Method]: ICaReport } }): React.ReactElement {
  const { ai, draft } = p;
  const [open, setOpen] = React.useState(false);
  const [said, setSaid] = React.useState<{ of: ICaDraft['plans']; text: string } | undefined>();
  const go = async (): Promise<void> => {
    const of = draft.plans;
    const text = await ai.ask(comparePrompt(draft, p.r), (a) => plainAnswer(a));
    if (text) setSaid({ of, text });
  };
  return (
    <div className={tt.ai} style={{ marginTop: 14 }}>
      <div className={tt.line}>
        <span style={{ flex: '1 1 260px' }}>
          <b>✨ 어느 결과가 나을지 AI에게 물어보기</b>
          <span className={tt.muted} style={{ display: 'block' }}>
            반 평균, 학생 수(상위·하위 20% 포함), 지킨 쌍의 수만 보냅니다. 학생 이름과 최고·최저 점수는 보내지 않습니다. 고르는 것은 담당자가 합니다.
          </span>
        </span>
        {!open && (
          <button type="button" className={`${tt.btn} ${tt.aiBtn}`} onClick={() => setOpen(true)}>
            물어보기
          </button>
        )}
      </div>
      {open && (
        <>
          <AiPick ai={ai} off={!!ai.busy} ask={p.ask} short />
          {!settingUp(ai) && (
            <>
              <AiError {...p} feature="classAssign" keep="위의 표를 보고 직접 고르셔도 됩니다." />
              {ai.busy ? (
                <Busy ai={ai} what="세 결과를 견주는 중입니다." />
              ) : (
                <button type="button" className={`${tt.btn} ${tt.aiBtn}`} style={{ marginTop: 10 }} disabled={!ai.who.ready} onClick={() => void go()}>
                  {said && said.of === draft.plans ? '다시 물어보기' : `${ai.name}에게 물어보기`}
                </button>
              )}
            </>
          )}
          {said && said.of === draft.plans && (
            <p className={tt.aiNote} style={{ whiteSpace: 'pre-wrap', color: 'var(--rs-text)', fontSize: 14 }} role="status">
              {said.text}
            </p>
          )}
        </>
      )}
    </div>
  );
}

/** 고른 결과 자세히: 반마다 성적대별 학생 수와 못 지킨 것 */
function Detail(p: ICompare & { back: () => void }): React.ReactElement {
  const { draft } = p;
  const at = draft.at!;
  const r = React.useMemo(() => report(draft, at), [draft, at]);
  const m = byKey(draft);
  const name = (k: string): string => shownName(draft, m[k]);
  const sides = usedSides(draft);
  return (
    <>
      <Extra draft={draft} r={r} />
      <div className={css.stats}>
        {sides.map((s) => (
          <div key={s} className={tt.card}>
            <span className={tt.muted}>{SIDE_NAME[s]} 평균 차이</span>
            <b>{gapText(draft, r.gap[s])}</b>
            <span className={tt.muted}>
              {rangeText(draft, s)}, {sideOf(draft, s).length}명
            </span>
          </div>
        ))}
        <div className={tt.card}>
          <span className={tt.muted}>1순위 반드시 분리</span>
          <b className={css.okText}>{firstText(r)}</b>
          <span className={tt.muted}>{r.skips ? `예외 말고 ${r.kept[1].of}쌍` : `${r.kept[1].of}쌍`}</span>
        </div>
        {([2, 3] as const).map((k) => (
          <div key={k} className={tt.card}>
            <span className={tt.muted}>{k === 2 ? '2순위 되도록 분리' : '3순위 같은 반'}</span>
            <b>{r.kept[k].of ? `${r.kept[k].n}/${r.kept[k].of}쌍` : '없음'}</b>
            <span className={tt.muted}>지킴</span>
          </div>
        ))}
      </div>
      <div className={tt.cols}>
        <div className={tt.card}>
          <div className={css.head}>
            <h3>반마다 성적이 얼마나 고른가요?</h3>
            {draft.method && <span className={tt.aiTag}>{METHOD_NAME[draft.method]} 결과{draft.edited ? ', 손으로 고침' : ''}</span>}
          </div>
          <div className={css.legend}>
            {BANDS.map((t, i) => (
              <span key={t}>
                <i className={css[`b${i}` as 'b0']} />
                {t}
              </span>
            ))}
          </div>
          <p className={tt.muted} style={{ margin: '0 0 8px' }}>
            막대 속 숫자는 학생 수입니다.{sides.length > 1 ? ` ${sides.map((s) => SIDE_NAME[s]).join(', ')}을 따로 셉니다.` : ''}
          </p>
          <div className={tt.scroll}>
            <table className={css.bandRow}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>인원</th>
                  <th>평균</th>
                  <th>최고</th>
                  <th>최저</th>
                  <th>성적대별 학생 수</th>
                </tr>
              </thead>
              <tbody>
                {sides.map((s) => (
                  <React.Fragment key={s}>
                    <tr>
                      <td colSpan={6} className={secOf(s)}>
                        <SideTag s={s} /> {r.gap[s] !== undefined && `반 평균 차이 ${gapText(draft, r.gap[s])}`}
                      </td>
                    </tr>
                    {r.rows
                      .filter((x) => x.side === s)
                      .map((x) => (
                        <tr key={x.c}>
                          <td>
                            <b>{x.c}반</b>
                          </td>
                          <td>{x.n}명</td>
                          <td>
                            <b>{point(x.mean, fine(draft))}</b>
                          </td>
                          <td>{point(x.best)}</td>
                          <td>{point(x.worst)}</td>
                          <td>
                            <span className={css.bands} role="img" aria-label={x.bands.map((n, i) => `${BANDS[i]} ${n}명`).join(', ')}>
                              {x.bands.map((n, i) => n > 0 && <i key={i} className={css[`b${i}` as 'b0']} style={{ flex: `${n} 1 0` }} title={`${BANDS[i]} ${n}명`}>{n}</i>)}
                            </span>
                          </td>
                        </tr>
                      ))}
                  </React.Fragment>
                ))}
              </tbody>
            </table>
          </div>
        </div>
        <div className={tt.side}>
          <div className={tt.card}>
            <h3>{r.miss.length ? `못 지킨 것 ${r.miss.length}가지` : r.skips ? '예외로 고르신 쌍 말고 모두 지켰습니다' : '모두 지켰습니다'}</h3>
            <ul className={css.sum}>
              {r.miss.slice(0, 30).map((x) => (
                <li key={`${x.rank}${x.a}${x.b}`} style={{ gridTemplateColumns: 'auto minmax(0, 1fr)' }}>
                  {x.rank === 'care' ? <span className={tt.aiTag}>챙길 학생</span> : x.rank === 'name' ? <span className={tt.aiTag}>같은 이름</span> : <span className={RANK_CSS[x.rank]}>{x.rank}순위</span>}
                  <b>
                    {name(x.a)}, {name(x.b)}
                  </b>
                  <p>{x.why}</p>
                </li>
              ))}
            </ul>
            {r.miss.length > 30 && <p className={tt.muted}>앞의 30가지만 보입니다.</p>}
          </div>
          <div className={tt.card}>
            <h3>지키는 차례</h3>
            <p style={{ margin: '6px 0 0' }}>1순위는 {r.skips ? '담당자가 예외로 고른 쌍 말고는 ' : ''}하나라도 어기면 결과를 내놓지 않습니다. 그다음 이름이 같은 학생을 서로 다른 반에 넣습니다. 인원과 성적을 고르게 맞추면서 2순위, 3순위를 차례로 지킵니다.</p>
          </div>
          <button type="button" className={`${tt.btn} ${tt.wide}`} style={{ marginTop: 0 }} onClick={p.back}>
            ← 세 가지 방법 견주기
          </button>
          {p.next}
        </div>
      </div>
    </>
  );
}

/** 1순위를 모두 지킬 수 없거나 나눌 수 없을 때: 까닭과 고치는 길 */
export function CaStop(p: { draft: ICaDraft; bad: ICaBad[]; change: CaChange; close: () => void; toStep: (n: number) => void }): React.ReactElement {
  const { draft, change } = p;
  const m = byKey(draft);
  const first = p.bad.some((x) => x.kind === 'clique' || x.kind === 'clash');
  return (
    <Win title={first ? '1순위를 모두 지킬 수 없어 나누지 않았습니다' : '아직 나눌 수 없습니다'} onClose={p.close} foot={<button type="button" className={`${tt.btn} ${tt.push}`} onClick={p.close}>닫기</button>}>
      <p style={{ margin: '0 0 12px' }}>아래를 고치면 바로 다시 나눌 수 있습니다. 넣은 내용은 그대로 있습니다.</p>
      {p.bad.map((x, i) => (
        <div key={i} className={css.bad}>
          <div className={css.head}>
            {(x.kind === 'clique' || x.kind === 'clash') && <span className={css.r1}>1순위</span>}
            {x.kind === 'clash' && <span className={css.r3}>3순위</span>}
            <b>{x.text}</b>
          </div>
          {x.ks && x.kind !== 'side' && (
            <div className={css.chips}>
              {x.ks.slice(0, 20).map((k) => (
                <span key={k} className={`${css.chip} ${css.chip1}`} style={{ padding: '6px 11px' }}>
                  {m[k] ? shownName(draft, m[k]) : '뺀 학생'}
                </span>
              ))}
            </div>
          )}
          <div className={tt.line} style={{ marginTop: 10 }}>
            {x.kind === 'clique' && (
              <>
                <span style={{ flex: '1 1 240px' }}>다른 것을 먼저 고치면 1순위를 가장 적게 어기는 안을 보여 드립니다. 직접 고쳐도 됩니다.</span>
                <button type="button" className={tt.btn} onClick={() => p.toStep(1)}>
                  이 묶음 고치기
                </button>
              </>
            )}
            {x.kind === 'clash' && (
              <>
                <span style={{ flex: '1 1 160px' }}>어느 쪽이 맞나요?</span>
                <button type="button" className={tt.btn} onClick={() => change((d) => dropPair(d, 3, x.ks![0], x.ks![1]))}>
                  분리만 남기기
                </button>
                <button type="button" className={tt.btn} onClick={() => change((d) => dropPair(d, 1, x.ks![0], x.ks![1]))}>
                  같은 반만 남기기
                </button>
              </>
            )}
            {x.kind !== 'clique' && x.kind !== 'clash' && (
              <button type="button" className={tt.btn} onClick={() => p.toStep(0)}>
                학생과 성적에서 고치기
              </button>
            )}
          </div>
        </div>
      ))}
    </Win>
  );
}
