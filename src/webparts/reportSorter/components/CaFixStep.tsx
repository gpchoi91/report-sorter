import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { CaAt, ICaDraft, RANKS, Rank, SIDES, SIDE_NAME, Side, bestPartner, broken, byKey, canPart, clashes, classesOf, moveTargets, moved, nameClashes, namesakes, newNames, newSkips, numbered, oneClass, rangeText, report, scoreOf, shownName, sideOf, swapped } from '../services/classAssign';
import { CaFixKind, CaOff, ICaAiFix, ICaMasked, fixPrompt, hasAsk, maskForAi, oddNow, peopleOf, readFix, sentText } from '../services/caAi';
import { planFix, softChange } from '../services/caFix';
import { ICaAiAll, MaskView, Who, settingUp } from './CaAiFill';
import { edge, fine, gapText, point } from './CaParts';
import { RANK_CSS } from './CaPairs';
import { AiError, AiPick, Busy } from './TtAi';

export interface IFixStep extends ICaAiAll {
  draft: ICaDraft;
  stale: boolean;
  set: (at: CaAt) => void;
  undo?: () => void;
  save: () => void;
  book: () => void;
  toPlan: () => void;
  wish: string;
  setWish: (t: string) => void;
  off: CaOff;
  setOff: (x: CaOff) => void;
}
/** 4. 고치고 받기: 학생을 고르면 옮길 수 있는 반이 보이고, 두 학생을 맞바꾼다 */
export function CaFixStep(p: IFixStep): React.ReactElement {
  const { draft } = p;
  const at = draft.at!;
  const used = SIDES.filter((s) => sideOf(draft, s).length > 0 && classesOf(draft, s).length > 0);
  const [side, setSide] = React.useState<Side>(used[0] || 'g');
  const [a, setA] = React.useState<string | undefined>();
  /** 바꿀 상대(학생) 또는 그냥 옮길 반 */
  const [b, setB] = React.useState<{ k?: string; c: number } | undefined>();
  const [hide, setHide] = React.useState(false);
  const m = React.useMemo(() => byKey(draft), [draft]);
  const name = (k: string): string => (m[k] ? shownName(draft, m[k]) : '');
  const bad = React.useMemo(() => broken(draft, at), [draft, at]);
  const twins = React.useMemo(() => (draft.wiped ? [] : nameClashes(draft, at)), [draft, at]);
  // 한 반뿐인 쪽(직업반)은 옮길 곳이 없어 따로 알린다
  const alone = twins.filter(([x]) => oneClass(draft, m[x].side!));
  const alike = twins.filter(([x]) => !oneClass(draft, m[x].side!));
  const r = React.useMemo(() => report(draft, at), [draft, at]);
  const inClass = React.useMemo(() => {
    const o: { [c: number]: string[] } = {};
    numbered(draft, at).forEach((x) => x.s.side === side && (o[x.c] = (o[x.c] || []).concat(x.s.k)));
    return o;
  }, [draft, at, side]);
  const ranks = React.useMemo(() => {
    const o: { [k: string]: Rank } = Object.create(null);
    RANKS.slice()
      .reverse()
      .forEach((q) => draft.groups[q].forEach((g) => g.forEach((k) => (o[k] = q))));
    return o;
  }, [draft.groups]);
  const sel = a && m[a] && at[a] !== undefined && m[a].side === side ? a : undefined;
  const to = sel ? moveTargets(draft, at, sel) : [];
  const cls = classesOf(draft, side);
  // 고른 학생의 반이 맨 앞에
  const order = sel ? [at[sel]].concat(cls.filter((c) => c !== at[sel])) : cls;
  const box = React.useRef<HTMLDivElement>(null);
  const choose = (k: string): void => {
    if (!sel || at[k] === at[sel]) {
      setA(k === sel ? undefined : k);
      setB(undefined);
      if (box.current) box.current.scrollLeft = 0;
      return;
    }
    setB({ k, c: at[k] });
  };
  const head = (c: number): void => {
    if (!sel || c === at[sel]) return;
    const best = bestPartner(draft, at, sel, c);
    setB({ k: best && best.b, c });
  };
  const done = (next: CaAt): void => {
    p.set(next);
    setA(undefined);
    setB(undefined);
  };
  return (
    <>
      {p.stale && (
        <div className={`${tt.card} ${tt.warn}`} style={{ marginBottom: 14 }}>
          <b>학생이나 분리·같은 반을 고친 뒤 다시 나누지 않았습니다.</b> 아래는 고치기 전에 나눈 결과입니다.{' '}
          <button type="button" className={tt.btn} onClick={p.toPlan}>
            3. 자동으로 나누기로 가기
          </button>
        </div>
      )}
      {bad.length > 0 && (
        <div className={tt.noteWarn} role="alert" style={{ marginBottom: 14 }}>
          이대로는 저장하거나 받을 수 없습니다.
          <ul className={tt.list}>
            {bad.map((x) => (
              <li key={x}>{x}</li>
            ))}
          </ul>
        </div>
      )}
      {!p.stale && alike.length > 0 && (
        <div className={tt.noteWarn} style={{ marginBottom: 14 }}>
          이름이 같은 학생이 같은 반에 있습니다: {alike.slice(0, 10).map(([x, y]) => `${at[x]}반 ${name(x)}, ${name(y)}`).join(' / ')}
          {alike.length > 10 && ` 외 ${alike.length - 10}쌍`}. {alike.some(([x]) => canPart(draft, x)) ? '한 학생을 다른 반으로 옮기거나 다시 나눠 주세요. 다시 나눠도 같으면 1순위와 얽혀 분리할 수 없는 것입니다. 이대로 저장할 수도 있습니다.' : alike.length > namesakes(draft).filter((x) => !oneClass(draft, x.side)).reduce((n, x) => n + x.least, 0) ? '이름이 같은 학생이 반 수보다 많아 모두 분리할 수는 없습니다. 손으로 옮긴 뒤라면 다시 나눠 더 흩을 수 있습니다. 이대로 저장할 수도 있습니다.' : '이름이 같은 학생이 반 수보다 많아 되도록 흩어 넣은 것입니다.'}
        </div>
      )}
      {!p.stale && r.skips && r.skips.some((x) => x.same) && (
        <div className={tt.noteWarn} style={{ marginBottom: 14 }}>
          1순위 예외로 고르신 학생이 같은 반에 있습니다: {hide ? `${r.skips.filter((x) => x.same).length}쌍` : r.skips.filter((x) => x.same).map((x) => `${at[x.a]}반 ${name(x.a)}, ${name(x.b)}`).join(' / ')}
        </div>
      )}
      {!p.stale && alone.length > 0 && (
        <div className={tt.noteWarn} style={{ marginBottom: 14 }}>
          한 반뿐이라 이름이 같은 학생이 함께 있습니다: {alone.slice(0, 10).map(([x, y]) => `${at[x]}반 ${name(x)}, ${name(y)}`).join(' / ')}
          {alone.length > 10 && ` 외 ${alone.length - 10}쌍`}
        </div>
      )}
      <div className={tt.cols} style={{ gridTemplateColumns: undefined }}>
        <div className={tt.card}>
          <div className={css.head}>
            <h3>{cls.length === 1 ? `${SIDE_NAME[side]}은 한 반이라 옮길 곳이 없습니다` : sel ? '초록색 반으로 옮길 수 있습니다' : '옮길 학생을 누르세요'}</h3>
            <span className={tt.push} />
            {used.length > 1 && (
              <span className={tt.seg}>
                {used.map((s) => (
                  <button key={s} type="button" aria-pressed={s === side} onClick={() => (setSide(s), setA(undefined), setB(undefined))}>
                    {SIDE_NAME[s]} {rangeText(draft, s)}
                  </button>
                ))}
              </span>
            )}
            <button type="button" className={tt.btn} aria-pressed={hide} onClick={() => setHide(!hide)}>
              {hide ? '👀 표시 보기' : '🙈 표시 숨기기'}
            </button>
          </div>
          <p className={tt.muted} style={{ margin: '6px 0 0' }}>
            {cls.length === 1 ? `다른 쪽으로 보낼 학생이 있으면 '학생과 성적'에서 고친 뒤 다시 나눕니다.` : `${SIDE_NAME[side]} 학생은 ${SIDE_NAME[side]} 안에서만 옮깁니다.`} {sel ? '고른 학생의 반이 맨 앞에 나오고, 옆으로 밀면 나머지 반이 보입니다.' : '반마다 이름 가나다순입니다.'}
          </p>
          <div className={css.classes} ref={box} tabIndex={0} role="group" aria-label={`${SIDE_NAME[side]} 반마다 학생`}>
            {order.map((c) => {
              const row = r.rows.filter((x) => x.c === c && x.side === side)[0];
              const t = to.filter((x) => x.c === c)[0];
              const tone = !t ? '' : t.state === 'me' ? css.me : t.state === 'ok' ? css.go : t.state === 'warn' ? css.poor : css.no;
              const say = !t ? '' : t.state === 'me' ? '고른 학생의 반' : t.state === 'ok' ? '옮길 수 있음' : t.skips ? `1순위 예외 학생이 있음${hide ? '' : `: ${t.skips.map(name).join(', ')}`}` : t.names ? `${t.state === 'no' ? '못 옮김: 이름이 같음' : '이름이 같은 학생이 있음'}${hide || t.names.length === t.ks.length ? '' : ', 2순위에도 안 맞음'}` : `${t.state === 'warn' ? (hide ? '되도록 피하기' : '2순위에 안 맞음') : '못 옮김'}${hide ? '' : `: ${t.state === 'no' ? '1순위 ' : ''}${t.ks.map(name).join(', ')}`}`;
              const Head = sel && t && t.state !== 'me' ? 'button' : 'div';
              return (
                <div key={c} className={`${css.cls} ${tone}`}>
                  <Head {...(Head === 'button' ? { type: 'button' as const, onClick: () => head(c), title: '이 반에서 바꾸기 좋은 학생 찾기' } : {})}>
                    <b>{c}반</b> {row ? row.n : 0}명
                    <br />
                    평균 {point(row && row.mean, fine(draft))}
                    <br />
                    <span className={tt.muted}>
                      최고 {edge(draft, row && row.best)}, 최저 {edge(draft, row && row.worst)}
                    </span>
                    {say && <em>{say}</em>}
                  </Head>
                  <ul>
                    {(inClass[c] || []).map((k) => {
                      const hit = t && t.ks.indexOf(k) >= 0 && !hide ? (t.state === 'no' ? css.hit1 : css.hit2) : '';
                      return (
                        <li key={k}>
                          <button type="button" aria-pressed={k === sel || (!!b && b.k === k)} className={k === sel ? css.sel : b && b.k === k ? css.mate : hit} onClick={() => choose(k)}>
                            {name(k)}
                            {!hide && ranks[k] && <span className={RANK_CSS[ranks[k]]}>{ranks[k]}순위</span>}
                            {!hide && draft.care.indexOf(k) >= 0 && (
                              <span title="따로 챙길 학생" aria-label="따로 챙길 학생">
                                ●
                              </span>
                            )}
                            <u>{edge(draft, scoreOf(draft, m[k]))}</u>
                          </button>
                        </li>
                      );
                    })}
                  </ul>
                </div>
              );
            })}
          </div>
        </div>
        <div className={tt.side}>
          {sel && !b && (
            <div className={`${tt.card} ${tt.cardPick}`}>
              <h3>{name(sel)}</h3>
              <p style={{ margin: '6px 0 0' }}>지금 {at[sel]}반입니다. 바꿀 학생을 누르거나, 반 이름을 누르면 바꾸기 좋은 학생을 찾아 줍니다.</p>
              <button type="button" className={tt.btn} style={{ marginTop: 10 }} onClick={() => setA(undefined)}>
                취소
              </button>
            </div>
          )}
          {sel && b && <Swap key={`${sel}${b.k}${b.c}`} draft={draft} at={at} a={sel} b={b} name={name} hide={hide} done={done} close={() => setB(undefined)} toMove={() => setB({ c: b.c })} />}
          {p.undo && (
            <button type="button" className={`${tt.btn} ${tt.wide}`} style={{ marginTop: 0 }} onClick={() => (p.undo!(), setA(undefined), setB(undefined))}>
              ↩ 방금 고친 것 되돌리기
            </button>
          )}
          <Say {...p} hide={hide} at={at} name={name} />
          <div className={tt.card}>
            <h3>다 고쳤으면</h3>
            <button type="button" className={`${tt.btn} ${tt.pri} ${tt.wide}`} disabled={bad.length > 0} onClick={p.save}>
              💾 저장하기
            </button>
            <button type="button" className={`${tt.btn} ${tt.go} ${tt.wide}`} disabled={bad.length > 0} onClick={p.book}>
              📊 엑셀로 받기
            </button>
            <p className={tt.muted} style={{ marginBottom: 0 }}>
              저장한 반 배정은 언제든 다시 열어 고칠 수 있습니다.
            </p>
          </div>
        </div>
      </div>
    </>
  );
}

/** 바꾸면 어떻게 되는지 미리 보고 바꾼다 */
function Swap(p: { draft: ICaDraft; at: CaAt; a: string; b: { k?: string; c: number }; name: (k: string) => string; hide: boolean; done: (at: CaAt) => void; close: () => void; toMove: () => void }): React.ReactElement {
  const { draft, at, a, b, name } = p;
  const side = byKey(draft)[a].side!;
  const next = b.k ? swapped(at, a, b.k) : moved(at, a, b.c);
  const who = b.k ? [a, b.k] : [a];
  const bad = clashes(draft, next, 1, who);
  const soft = softChange(draft, at, next);
  const alike = newNames(draft, at, next);
  const free = newSkips(draft, at, next);
  const stop = bad.length > 0 || alike.some(([x]) => canPart(draft, x));
  const was = report(draft, at);
  const now = report(draft, next);
  const mean = (r: typeof was, c: number): string => {
    const x = r.rows.filter((q) => q.c === c && q.side === side)[0];
    return `${point(x && x.mean, 2)}${b.k ? '' : ` (${x ? x.n : 0}명)`}`;
  };
  return (
    <div className={`${tt.card} ${tt.cardPick}`}>
      <h3>{b.k ? '서로 바꾸기' : '바꾸지 않고 옮기기만'}</h3>
      <p style={{ margin: '8px 0 0' }}>
        <b>{name(a)}</b> {at[a]}반 → {b.c}반
        {b.k && (
          <>
            <br />
            <b>{name(b.k)}</b> {b.c}반 → {at[a]}반
          </>
        )}
      </p>
      <table className={css.mini}>
        <thead>
          <tr>
            <th />
            <th>지금 평균</th>
            <th>바꾸면</th>
          </tr>
        </thead>
        <tbody>
          {[at[a], b.c].map((c) => (
            <tr key={c}>
              <td>{c}반</td>
              <td>{mean(was, c)}</td>
              <td>
                <b>{mean(now, c)}</b>
              </td>
            </tr>
          ))}
        </tbody>
      </table>
      <p style={{ margin: 0, fontSize: 14 }}>
        {was.gap[side] !== undefined && `${SIDE_NAME[side]} 평균 차이: 지금 ${gapText(draft, was.gap[side])}, 바꾸면 ${gapText(draft, now.gap[side])}. `}
        {!stop && !free.length && '1순위는 그대로 지킵니다.'}
      </p>
      {bad.length > 0 && (
        <p className={tt.badText} role="alert">
          바꿀 수 없습니다. 1순위로 분리해야 하는 {p.hide ? '학생이' : `${bad.map((x) => x.map(name).join(', ')).join(' / ')} 학생이`} 같은 반이 됩니다.
        </p>
      )}
      {!stop && free.map(([x, y]) => (
        <p key={`${x}${y}`} className={tt.warnText}>
          1순위 예외로 고르신 {p.hide ? '두' : `${name(x)}, ${name(y)}`} 학생이 같은 반이 됩니다.
        </p>
      ))}
      {!bad.length &&
        alike.map(([x, y]) => (
          <p key={`${x}${y}`} className={canPart(draft, x) ? tt.badText : tt.warnText} role={canPart(draft, x) ? 'alert' : undefined}>
            {canPart(draft, x) && '바꿀 수 없습니다. '}이름이 같은 {name(x)}, {name(y)} 학생이 같은 반이 됩니다.
          </p>
        ))}
      {!stop && soft[2] > 0 && <p className={tt.warnText}>2순위(되도록 분리) {soft[2]}쌍이 같은 반이 됩니다.</p>}
      {!stop && soft[3] > 0 && <p className={tt.warnText}>3순위(같은 반) {soft[3]}쌍이 다른 반이 됩니다.</p>}
      {!b.k && !stop && <p className={tt.warnText}>두 반의 인원이 달라집니다.</p>}
      <div className={tt.line} style={{ marginTop: 10 }}>
        <button type="button" className={`${tt.btn} ${tt.pri}`} disabled={stop} onClick={() => p.done(next)}>
          {b.k ? '바꾸기' : '옮기기'}
        </button>
        <button type="button" className={tt.btn} onClick={p.close}>
          취소
        </button>
        {b.k && (
          <button type="button" className={tt.text} onClick={p.toMove}>
            {name(a)}만 옮기기
          </button>
        )}
      </div>
    </div>
  );
}

const ASK: { [k in CaFixKind]: (c?: number) => string } = {
  옮기기: (c) => `${c}반으로 옮기기`,
  빼기: (c) => (c ? `${c}반이 아닌 반으로` : '다른 반으로'),
  맞바꾸기: () => '서로 바꾸기',
  떼기: () => '서로 다른 반으로 분리하기',
  함께: () => '같은 반에 두기'
};
/** 말로 고치기: AI는 부탁을 정리만 하고, 누구와 바꿀지는 자동 계산이 정한다 */
function Say(p: IFixStep & { hide: boolean; at: CaAt; name: (k: string) => string }): React.ReactElement {
  const { draft, ai, at, wish } = p;
  const people = peopleOf(p.data);
  const mask = React.useMemo(() => maskForAi(wish, draft, people), [wish, draft, people]);
  const { off, setOff } = p;
  const [got, setGot] = React.useState<{ fix: ICaAiFix; m: ICaMasked; at: CaAt; odd: ICaMasked['odd'] } | undefined>();
  const [pick, setPick] = React.useState<{ [n: number]: string }>({});
  const text = sentText(mask, off);
  const named = /학생\d/.test(text);
  const asked = hasAsk(mask, off);
  const some = named && asked;
  const live = got && got.at === at ? got : undefined;
  const plan = React.useMemo(() => (live ? planFix(draft, at, live.fix.asks, pick, p.hide) : undefined), [live, draft, at, pick, p.hide]);
  const twins = live ? live.fix.asks.reduce((l: ICaMasked['who'], x) => l.concat(x.who.filter((w) => w.ks.length > 1 && l.indexOf(w) < 0)), []) : [];
  /** AI가 되돌려 준 글의 번호를 이 화면에서만 이름으로 */
  const real = (t: string, mk: ICaMasked): string =>
    t.replace(/학생\s?(\d+)/g, (all, n: string) => {
      const w = mk.who.filter((x) => x.n === Number(n))[0];
      return w && w.ks.length === 1 ? p.name(w.ks[0]) || all : all;
    });
  const send = async (): Promise<void> => {
    const r = await ai.ask(fixPrompt(text, draft), (a, by) => readFix(a, mask, by));
    if (!r) return;
    setPick({});
    setGot({ fix: r, m: mask, at, odd: oddNow(mask, off) });
  };
  const close = (): void => {
    setGot(undefined);
    p.setWish('');
    setOff({});
  };
  return (
    <div className={`${tt.ai} ${tt.aiFix}`}>
      <h3 style={{ marginBottom: 8 }}>✨ 말로 고치기</h3>
      <AiPick short ai={ai} off={!!ai.busy} ask={p.ask} />
      {!settingUp(ai) && (
        <>
          <AiError {...p} feature="classAssign" keep="적은 말은 그대로 있습니다. 학생을 눌러 손으로 바꿀 수도 있습니다." />
          <textarea
            aria-label="고치고 싶은 것"
            className={tt.wish}
            rows={3}
            maxLength={1000}
            value={wish}
            disabled={!!ai.busy}
            placeholder="보기: ○○○는 3반 말고 다른 반으로"
            onChange={(e) => {
              p.setWish(e.target.value);
              setOff({});
              setGot(undefined);
            }}
          />
          {wish.trim() && (
            <>
              <span className={tt.muted}>AI에 실제로 보내는 글</span>
              <div style={{ marginBottom: 8 }}>
                <MaskView busy={!!ai.busy} m={mask} off={off} set={(x, v) => (setOff({ ...off, [x]: v }), setGot(undefined))} />
              </div>
            </>
          )}
          {ai.busy ? (
            <Busy ai={ai} what="부탁을 정리하는 중입니다." />
          ) : (
            !live && (
              <button type="button" className={`${tt.btn} ${tt.aiBtn}`} style={{ marginTop: 8 }} disabled={!some || !ai.who.ready} onClick={() => void send()}>
                ✨ 확인했으니 보내기
              </button>
            )
          )}
          {!live && <p className={tt.muted} style={{ marginBottom: 0 }}>{wish.trim() && !named ? mask.who.length ? '학생을 모두 지웠습니다. 지운 번호를 다시 누르면 보낼 수 있습니다.' : '글에서 학생 이름을 찾지 못했습니다. 이름을 성까지, 다른 말과 띄어서 적어 주세요.' : wish.trim() && !asked ? "어떻게 할지 적은 말이 없습니다. 이렇게 적어 주세요. 보기: '○○○은 1반 말고 다른 반으로', '○○○을 3반으로 옮겨 줘', '○○○이랑 ○○○ 바꿔 줘'" : '이름은 번호로 바꾸고, 줄 그은 말 말고는 적은 그대로 보냅니다. 남은 이름이 있거나 보내고 싶지 않은 말은 눌러서 지워 주세요. 바꾸기 전에 자동 계산이 1순위를 지키는지, 이름이 같은 학생이 한 반이 되지 않는지 다시 확인합니다.'}</p>}
          {live && plan && (
            <div className={tt.card} style={{ marginTop: 10 }}>
              {twins.map((w) => (
                <p key={w.n} style={{ margin: '0 0 8px' }}>
                  <Who draft={draft} w={w} pick={pick} set={(n, k) => setPick({ ...pick, [n]: k })} />
                </p>
              ))}
              {live.fix.asks.length > 0 && (
                <>
                  <b>이렇게 알아들었습니다</b>
                  <ul className={tt.list}>
                    {live.fix.asks.map((x, i) => (
                      <li key={i}>
                        {x.who.map((w) => (w.ks.length === 1 ? p.name(w.ks[0]) : pick[w.n] ? p.name(pick[w.n]) : '고를 학생')).join(', ')}: {ASK[x.kind](x.c)}
                      </li>
                    ))}
                  </ul>
                  {live.fix.asks.some((x) => x.who.some((w) => live.odd[w.n] || (w.unsure && w.ks.length === 1))) && <p className={tt.warnText}>보내지 않은 말이 있거나 성 없이 적은 이름이 있습니다. 적은 말과 맞는지 봐 주세요.</p>}
                </>
              )}
              {plan.steps.length > 0 && (
                <>
                  <b>이렇게 바꿉니다</b>
                  <ul className={tt.list}>
                    {plan.steps.map((s, i) => (
                      <li key={i}>
                        {p.name(s.a)} {s.back}반 → {s.to}반, {p.name(s.b)} {s.to}반 → {s.back}반
                      </li>
                    ))}
                  </ul>
                </>
              )}
              {plan.fails.concat(plan.notes || [], live.fix.cant.map((x) => real(x, live.m))).map((x) => (
                <p key={x} className={tt.warnText}>
                  {x}
                </p>
              ))}
              {!plan.steps.length && !plan.fails.length && !live.fix.cant.length && <p style={{ margin: 0 }}>{live.fix.asks.length ? '이미 부탁하신 대로 되어 있습니다.' : '바꿀 것을 찾지 못했습니다. 누구를 어떻게 할지 조금 더 분명히 적어 주세요.'}</p>}
              <div className={tt.line} style={{ marginTop: 10 }}>
                {plan.steps.length > 0 && (
                  <button
                    type="button"
                    className={`${tt.btn} ${tt.pri}`}
                    onClick={() => {
                      p.set(plan.at);
                      close();
                    }}
                  >
                    바꾸기
                  </button>
                )}
                <button type="button" className={tt.btn} onClick={() => setGot(undefined)}>
                  취소
                </button>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
