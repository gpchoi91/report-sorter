import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { ICaDraft, RANKS, RANK_NAME, Rank, byKey, shownName } from '../services/classAssign';
import { CaOff, ICaAiFill, ICaMasked, ICaWho, applyFill, fillPrompt, hiddenAt, maskForAi, oddNow, peopleOf, readFill, sentText } from '../services/caAi';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { CaAsk, CaChange } from './CaParts';
import { AiError, AiPick, Busy } from './TtAi';
import { ICaAi } from './useCaAi';

export interface ICaAiAll {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  ai: ICaAi;
  ask: CaAsk;
}
export const settingUp = (ai: ICaAi): boolean => ai.who.by === 'claude' && ai.who.setup && !ai.busy;
/** 같은 이름이 여럿이면 누구인지 고르는 칸 */
export function Who(p: { draft: ICaDraft; w: ICaWho; pick: { [n: number]: string }; set: (n: number, k: string) => void }): React.ReactElement {
  const m = byKey(p.draft);
  const { w } = p;
  if (w.ks.length === 1) return <b>{m[w.ks[0]] ? shownName(p.draft, m[w.ks[0]]) : '없는 학생'}</b>;
  return (
    <select aria-label="이름이 같은 학생 가운데 고르기" value={p.pick[w.n] || ''} onChange={(e) => p.set(w.n, e.target.value)}>
      <option value="">누구인지 고르기</option>
      {w.ks.map((k) => (
        <option key={k} value={k}>
          {m[k] ? `${m[k].name} ${m[k].id || m[k].exam || ''}` : ''}
        </option>
      ))}
    </select>
  );
}
/** AI에 실제로 가는 글. 낱말을 눌러 더 지울 수 있다. 뺀 말은 되살릴 수 없고, 이름으로 보여 가려 둔 말만 눌러서 보낼 수 있다 */
export function MaskView(p: { m: ICaMasked; busy?: boolean; off: CaOff; set: (at: string, off: boolean) => void }): React.ReactElement {
  const some = (f: (t: ICaMasked['lines'][0][0], at: string) => boolean): boolean => p.m.lines.some((l, i) => l.some((t, j) => f(t, `${i}-${j}`)));
  const gone = some((t, at) => hiddenAt(t, p.off[at]));
  const maybe = some((t, at) => t.kind === 'maybe' && hiddenAt(t, p.off[at]));
  return (
    <>
      <div className={css.mask}>
        {p.m.lines.map((l, i) => (
          <div key={i}>
            {l.map((t, j) => {
              const at = `${i}-${j}`;
              if (t.kind === 'gap') return <span key={at}>{t.t}</span>;
              if (t.kind === 'cut')
                return (
                  <span key={at} className={css.cut} title="보내지 않는 말">
                    {t.t}
                  </span>
                );
              const off = hiddenAt(t, p.off[at]);
              return (
                <button key={at} type="button" disabled={p.busy} aria-pressed={off} title={off ? (t.kind === 'maybe' ? '이름으로 보여 가렸습니다. 이름이 아니면 눌러서 보내기' : '다시 보내기') : '눌러서 지우기'} className={off ? `${css.cut} ${t.kind === 'maybe' ? css.maybe : ''}` : t.kind === 'stu' ? css.stu : ''} onClick={() => p.set(at, !off)}>
                  {t.kind === 'stu' ? `학생${t.n}` : t.t}
                </button>
              );
            })}
            {!l.length && ' '}
          </div>
        ))}
      </div>
      {gone && (
        <p className={css.maskNote}>
          <span className={css.cut}>줄 그은 말</span>은 AI에 보내지 않습니다.{maybe && ' 밑에 점선이 있는 말은 이름으로 보여 가린 것이니, 이름이 아니면 눌러서 보내세요.'}
        </p>
      )}
    </>
  );
}

interface IGot {
  /** 보낼 때 뺀 말이 있던 문장의 학생 */
  odd: ICaMasked['odd'];
  fill: ICaAiFill;
  name: string;
}
/** 2. 분리와 같은 반을 AI로 채우기. 적은 글은 이 화면에만 있고 저장하지 않는다 */
export function CaAiFill(p: ICaAiAll & { draft: ICaDraft; change: CaChange; wish: string; setWish: (t: string) => void; off: CaOff; setOff: (x: CaOff) => void; close: (text?: string) => void }): React.ReactElement {
  const { draft, ai, wish } = p;
  const people = peopleOf(p.data);
  const m = React.useMemo(() => maskForAi(wish, draft, people), [wish, draft, people]);
  const { off, setOff } = p;
  const [got, setGot] = React.useState<IGot | undefined>();
  const [on, setOn] = React.useState<{ [id: string]: boolean }>({});
  const [rank, setRank] = React.useState<{ [id: string]: Rank }>({});
  const [pick, setPick] = React.useState<{ [n: number]: string }>({});
  const text = sentText(m, off);
  const unclear = oddNow(m, off);
  const some = /학생\d/.test(text);
  const map = byKey(draft);
  const names = (w: ICaWho): string => w.ks.map((k) => (map[k] ? shownName(draft, map[k]) : '')).join(' 또는 ');
  const send = async (): Promise<void> => {
    const r = await ai.ask(fillPrompt(text), (a, by) => readFill(a, m, by));
    if (!r) return;
    setGot({ fill: r, name: ai.name, odd: unclear });
    setRank({});
    setPick({});
    // 확실하지 않은 것은 체크를 꺼 둔다
    const start: { [id: string]: boolean } = {};
    r.items.forEach((x) => (start[x.id] = !x.ask && x.who.every((w) => w.ks.length === 1 && !w.unsure && !unclear[w.n])));
    setOn(start);
  };
  /** 체크했는데 누구인지나 순위를 아직 안 고른 것 */
  const wait = got ? got.fill.items.filter((x) => on[x.id] && ((x.ask && !rank[x.id]) || x.who.some((w) => w.ks.length > 1 && !pick[w.n]))) : [];
  const ready = got ? got.fill.items.filter((x) => on[x.id] && x.who.every((w) => w.ks.length === 1 || !!pick[w.n])) : [];
  const apply = (): void => {
    const r = applyFill(draft, ready, pick, rank);
    p.change((d) => applyFill(d, ready, pick, rank).draft);
    p.setWish('');
    p.close(r.n ? `${r.n}묶음을 넣었습니다. 아래에서 확인해 주세요.` : '이미 들어 있는 묶음이라 바뀐 것이 없습니다.');
  };
  return (
    <>
      <div className={tt.ai}>
        <div className={tt.line}>
          <h3>✨ AI로 채우기</h3>
          <button type="button" className={`${tt.btn} ${tt.push}`} onClick={() => p.close()}>
            닫기
          </button>
        </div>
        <AiPick ai={ai} off={!!ai.busy} ask={p.ask} />
        {!settingUp(ai) && (
          <>
            <AiError {...p} feature="classAssign" keep="적은 글은 그대로 있습니다. '＋ 학생 고르기'로 직접 넣을 수도 있습니다." />
            <div className={css.two} style={{ marginBottom: 0 }}>
              <label>
                <b>1. 담당자가 적거나 붙여 넣은 글</b>
                <textarea
                  className={tt.wish}
                  rows={6}
                  maxLength={6000}
                  value={wish}
                  disabled={!!ai.busy}
                  placeholder={'보기: 1반 ○○○이랑 3반 ○○○은 꼭 분리해 주세요.\n○○○는 ○○○랑 같은 반이면 좋겠어요.'}
                  onChange={(e) => {
                    p.setWish(e.target.value);
                    setOff({});
                    setGot(undefined);
                  }}
                />
              </label>
              <div>
                <b>2. AI에 실제로 보내는 글</b> <span className={tt.muted}>눌러서 더 지울 수 있음</span>
                <MaskView
                  busy={!!ai.busy}
                  m={m}
                  off={off}
                  set={(at, v) => {
                    setOff({ ...off, [at]: v });
                    setGot(undefined);
                  }}
                />
              </div>
            </div>
            {ai.busy ? (
              <Busy ai={ai} what="글을 순위별로 정리하는 중입니다." />
            ) : (
              <div className={tt.line} style={{ marginTop: 12 }}>
                <button type="button" className={`${tt.btn} ${tt.aiBtn}`} disabled={!some || !ai.who.ready} onClick={() => void send()}>
                  ✨ 확인했으니 보내기
                </button>
                <span className={tt.muted}>
                  {wish.trim() && !some ? m.who.length ? '학생을 모두 지웠습니다. 지운 번호를 다시 누르면 보낼 수 있습니다.' : '글에서 넣어 둔 학생의 이름을 찾지 못했습니다. 이름을 성까지, 다른 말과 띄어서 적어 주세요.' : '이름은 번호로 바꾸고, 줄 그은 말 말고는 적은 그대로 보냅니다. 남은 이름이나 민감한 말이 있으면 눌러서 지워 주세요.'}
                </span>
              </div>
            )}
          </>
        )}
        {got && !ai.busy && (
          <div className={tt.card} style={{ marginTop: 14 }}>
            <b>{got.fill.items.length ? `${got.name}이 정리한 것입니다. 맞는 것만 체크해 넣어 주세요.`.replace('클로드이', '클로드가') : '분리하거나 같은 반에 둘 학생을 찾지 못했습니다. 누구를 어떻게 할지 조금 더 분명히 적어 주세요.'}</b>
            <div style={{ marginTop: 8 }}>
              {got.fill.items.map((x) => {
                const odd = x.who.filter((w) => w.unsure);
                return (
                  <div key={x.id} className={css.aiItem}>
                    <input type="checkbox" className={tt.check} aria-label={x.who.map(names).join(', ')} checked={!!on[x.id]} onChange={(e) => setOn({ ...on, [x.id]: e.target.checked })} />
                    <span>
                      {x.who.map((w, i) => (
                        <React.Fragment key={w.n}>
                          {i > 0 && ', '}
                          <Who draft={draft} w={w} pick={pick} set={(n, k) => setPick({ ...pick, [n]: k })} />
                        </React.Fragment>
                      ))}
                      {x.ask && <span className={tt.warnText}> 분리인지 같은 반인지 정해 주세요.</span>}
                      {!x.ask && odd.length > 0 && <span className={tt.warnText}> 이 학생이 맞는지 봐 주세요.</span>}
                      {!x.ask && !odd.length && x.who.some((w) => got.odd[w.n]) && <span className={tt.warnText}> 보내지 않은 말이 있는 문장입니다. 적은 글과 맞는지 봐 주세요.</span>}
                    </span>
                    <select aria-label="순위" value={rank[x.id] || (x.ask ? '' : x.rank)} onChange={(e) => (setRank({ ...rank, [x.id]: Number(e.target.value) as Rank }), setOn({ ...on, [x.id]: true }))}>
                      {x.ask && !rank[x.id] && <option value="">고르기</option>}
                      {RANKS.map((r) => (
                        <option key={r} value={r}>
                          {r}순위 {RANK_NAME[r]}
                        </option>
                      ))}
                    </select>
                  </div>
                );
              })}
            </div>
            {got.fill.lost.length > 0 && <p className={tt.warnText}>정리하지 못한 학생: {got.fill.lost.map(names).join(', ')}. 필요하면 직접 넣어 주세요.</p>}
            {got.fill.items.length > 0 && (
              <button type="button" className={`${tt.btn} ${tt.go}`} style={{ marginTop: 10 }} disabled={!ready.length || wait.length > 0} onClick={apply}>
                체크한 {ready.length}묶음 넣기
              </button>
            )}
            {wait.length > 0 && <p className={tt.warnText}>체크한 것 가운데 누구인지나 순위를 고르지 않은 것이 있습니다. 고르거나 체크를 풀어 주세요.</p>}
          </div>
        )}
      </div>
      <div className={css.two}>
        <div className={tt.card}>
          <h3>AI에 보내는 것과 보내지 않는 것</h3>
          <div className={css.ok3}>
            <div>
              <span className={tt.okTag}>보냄</span> 적은 말 그대로(까닭도 적었으면 함께), 학생은 번호로
            </div>
            <div>
              <span className={tt.okTag}>보냄</span> 결과를 물어볼 때만 반별 평균과 학생 수(상위·하위 20% 포함), 지킨 쌍의 수
            </div>
            <div>
              <span className={tt.badTag}>안 보냄</span> 건강, 학교폭력, 가정 사정 같은 민감한 말
            </div>
            <div>
              <span className={tt.badTag}>안 보냄</span> 학생과 선생님 이름, 학번, 전화번호, 점수, 따로 챙길 학생 표시
            </div>
          </div>
        </div>
        <div className={tt.card}>
          <h3>누가 무엇을 하나요?</h3>
          <div className={css.ok3}>
            <div>
              <span className={tt.aiTag}>AI</span> 글을 읽어 순위별로 정리, 말로 고치기, 결과 견주기
            </div>
            <div>
              <span className={tt.aiTag}>자동 계산</span> 성적을 고르게 나누고 1순위를 지켰는지 마지막에 확인
            </div>
          </div>
        </div>
      </div>
    </>
  );
}
