import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { CareHow, ICaDraft, RANKS, RANK_NAME, Rank, Side, addGroup, byKey, crossTogether, dropGroup, dropPair, nameTogether, namesakes, oneClass, pairKey, setGroup, shownName, classesOf, sideOf, skipped, unskip, SIDES, SIDE_NAME } from '../services/classAssign';
import { CaChange, PickStudents, SideTag } from './CaParts';

const HINT: { [r in Rank]: string } = {
  1: '갈등이 있는 학생입니다. 한 쌍도 같은 반이 되지 않습니다.',
  2: '함께 있으면 장난이 심해지는 학생입니다. 여러 명을 한 묶음으로 넣을 수 있습니다.',
  3: '아는 친구와 같은 반이면 좋은 학생입니다.'
};
const CHIP: { [r in Rank]: string } = { 1: css.chip1, 2: css.chip2, 3: css.chip3 };
export const RANK_CSS: { [r in Rank]: string } = { 1: css.r1, 2: css.r2, 3: css.r3 };
const SHOW = 9;

/** 묶음에 든 학생들의 쪽(모두 같으면 하나) */
export function sidesIn(d: ICaDraft, ks: string[]): Side[] {
  const m = byKey(d);
  return SIDES.filter((s) => ks.some((k) => m[k] && m[k].side === s));
}

/** 2. 분리·같은 반 배정 */
export function CaPairs(p: { draft: ICaDraft; change: CaChange; toAi: () => void; next: React.ReactNode }): React.ReactElement {
  const { draft, change } = p;
  const m = byKey(draft);
  const name = (k: string): string => (m[k] ? shownName(draft, m[k]) : '');
  const [open, setOpen] = React.useState<{ r: Rank; i?: number } | 'care' | undefined>();
  const [more, setMore] = React.useState<{ [r: number]: boolean }>({});
  const cross = crossTogether(draft);
  const alike = namesakes(draft);
  const free = skipped(draft);
  const mates = nameTogether(draft).filter(([a, b]) => !free.some(([x, y]) => pairKey(x, y) === pairKey(a, b)));
  const job = sideOf(draft, 'j').length > 0;
  return (
    <div className={tt.cols}>
      <div className={tt.stack}>
        {RANKS.map((r) => {
          const l = draft.groups[r];
          const shown = more[r] ? l : l.slice(0, SHOW);
          return (
            <section key={r} className={tt.card} aria-label={RANK_NAME[r]}>
              <div className={css.head}>
                <span className={RANK_CSS[r]}>{r}순위</span>
                <h3>{RANK_NAME[r]}</h3>
                <span className={tt.muted}>{l.length ? `${l.length}묶음` : '아직 없음'}</span>
                <button type="button" className={`${tt.btn} ${tt.push}`} onClick={() => setOpen({ r })}>
                  ＋ 학생 고르기
                </button>
              </div>
              <p style={{ margin: '8px 0 0' }} className={tt.muted}>
                {r === 1 && free.length > 0 ? '갈등이 있는 학생입니다. 아래 예외로 고르신 쌍 말고는 한 쌍도 같은 반이 되지 않습니다.' : HINT[r]}
              </p>
              {l.length > 0 && (
                <div className={css.chips}>
                  {shown.map((g, i) => (
                    <span key={g.join()} className={`${css.chip} ${CHIP[r]}`}>
                      <button type="button" title="눌러서 고치기" onClick={() => setOpen({ r, i })}>
                        {sidesIn(draft, g).map((s) => (
                          <SideTag key={s} s={s} />
                        ))}
                        {g.map((k, n) => (
                          <React.Fragment key={k}>
                            {n > 0 && <i>{r === 3 ? '+' : '↔'}</i>}
                            <span>{name(k)}</span>
                          </React.Fragment>
                        ))}
                      </button>
                      <button type="button" aria-label={`${g.map(name).join(', ')} 묶음 지우기`} onClick={() => change((d) => dropGroup(d, r, i))}>
                        ✕
                      </button>
                    </span>
                  ))}
                </div>
              )}
              {l.length > SHOW && (
                <button type="button" className={tt.link} aria-expanded={!!more[r]} onClick={() => setMore({ ...more, [r]: !more[r] })}>
                  {more[r] ? '접기' : `${l.length - SHOW}묶음 더 보기`}
                </button>
              )}
              {r === 1 && free.length > 0 && (
                <div role="group" aria-label="1순위 예외" className={css.alike}>
                  <div className={css.head}>
                    <b>예외로 고르신 쌍</b>
                    <span className={tt.muted}>1순위를 모두 지킬 수 없어 같은 반이 될 수 있습니다. ✕를 누르면 다시 반드시 분리합니다.</span>
                  </div>
                  <div className={css.chips}>
                    {free.map(([a, b]) => (
                      <span key={pairKey(a, b)} className={`${css.chip} ${css.chip2}`}>
                        <span style={{ padding: '7px 4px 7px 11px', fontWeight: 600 }}>
                          {name(a)}, {name(b)}
                        </span>
                        <button type="button" aria-label={`${name(a)}, ${name(b)} 예외 풀기`} onClick={() => change((d) => unskip(d, a, b))}>
                          ✕
                        </button>
                      </span>
                    ))}
                  </div>
                </div>
              )}
              {r === 1 && alike.length > 0 && (
                <div role="group" aria-label="이름이 같은 학생" className={css.alike}>
                  <div className={css.head}>
                    <span className={css.auto}>자동</span>
                    <b>이름이 같은 학생</b>
                    <span className={tt.muted}>{alike.length}묶음</span>
                  </div>
                  {alike.some((x) => x.apart.length > 0 && !oneClass(draft, x.side)) && (
                    <p style={{ margin: '6px 0 0' }} className={tt.muted}>
                      고르지 않아도 저절로 서로 다른 반에 넣습니다.
                    </p>
                  )}
                  <div className={css.chips}>
                    {(more[0] ? alike : alike.slice(0, SHOW)).map((x) => (
                      <span key={x.ks.join()} className={`${css.chip} ${css.chip5}`}>
                        <SideTag s={x.side} />
                        {x.ks.map((k, n) => (
                          <React.Fragment key={k}>
                            {n > 0 && <i>{x.together.some((p) => p.indexOf(x.ks[n - 1]) >= 0 && p.indexOf(k) >= 0) ? '+' : '↔'}</i>}
                            <span>{name(k)}</span>
                          </React.Fragment>
                        ))}
                      </span>
                    ))}
                  </div>
                  {alike.length > SHOW && (
                    <button type="button" className={tt.link} aria-expanded={!!more[0]} onClick={() => setMore({ ...more, 0: !more[0] })}>
                      {more[0] ? '접기' : `${alike.length - SHOW}묶음 더 보기`}
                    </button>
                  )}
                  {alike
                    .filter((x) => !x.fits)
                    .map((x) => (
                      <p key={x.ks[0]} className={tt.warnText}>
                        {oneClass(draft, x.side) ? `${SIDE_NAME[x.side]}은 한 반이라 이름이 같은 ${x.name} 학생 ${x.ks.length}명이 같은 반이 됩니다.` : `${SIDE_NAME[x.side]}은 ${classesOf(draft, x.side).length}개 반인데 ${x.name} 학생이 ${x.ks.length}명이라 모두 다른 반에 넣을 수는 없습니다. 되도록 흩어 넣습니다.`}
                      </p>
                    ))}
                  {mates.map(([a, b]) => (
                    <p key={`${a}${b}`} className={tt.warnText}>
                      {name(a)}, {name(b)} 학생은 같은 반에 두기로 하셔서 나누지 않습니다.
                    </p>
                  ))}
                </div>
              )}
            </section>
          );
        })}
        {cross.map(([a, b]) => {
          const [g, s] = SIDES.indexOf(m[a].side!) <= SIDES.indexOf(m[b].side!) ? [a, b] : [b, a];
          return (
            <div key={`${a}${b}`} className={`${tt.card} ${tt.warn}`}>
              ⚠️ <b>{name(g)}</b>({SIDE_NAME[m[g].side!]}), <b>{name(s)}</b>({SIDE_NAME[m[s].side!]}) 학생은 같은 반에 둘 수 없습니다. 늘 서로 다른 반이 됩니다.{' '}
              <button type="button" className={tt.link} onClick={() => change((d) => dropPair(d, 3, a, b))}>
                3순위에서 빼기
              </button>
            </div>
          );
        })}
        <div className={tt.card}>
          <p style={{ margin: 0 }}>{job ? '일반반, 과중반, 직업반 학생은 서로 저절로 다른 반이 되므로 분리에 넣지 않아도 됩니다.' : '일반반 학생과 과중반 학생은 저절로 다른 반이 되므로 분리에 넣지 않아도 됩니다.'}</p>
          <p style={{ margin: '4px 0 0' }}>✏️ 까닭을 적는 칸은 두지 않았습니다. 누구를 분리하고 누구를 같은 반에 둘지만 저장합니다.</p>
        </div>
      </div>
      <div className={tt.side}>
        <section className={tt.card} aria-label="따로 챙길 학생">
          <h3>따로 챙길 학생</h3>
          <p style={{ margin: '6px 0 0' }} className={tt.muted}>
            까닭은 적지 않고 이름만 고릅니다. AI에도 엑셀에도 넣지 않습니다.
          </p>
          <div className={css.chips}>
            {draft.care.map((k) => (
              <span key={k} className={`${css.chip} ${css.chip4}`}>
                <button type="button" onClick={() => setOpen('care')}>
                  {name(k)}
                </button>
                <button type="button" aria-label={`${name(k)} 표시 지우기`} onClick={() => change((d) => ({ ...d, care: d.care.filter((x) => x !== k) }))}>
                  ✕
                </button>
              </span>
            ))}
            <button type="button" className={tt.add} aria-label="따로 챙길 학생 고르기" onClick={() => setOpen('care')}>
              ＋
            </button>
          </div>
          <fieldset className={css.radios}>
            <legend>이 학생들은</legend>
            {([
              ['same', '같은 반에 두기', ''],
              ['apart', '서로 다른 반에 두기', ''],
              ['none', '아직 안 정함', '표시만 해 둠']
            ] as [CareHow, string, string][]).map(([v, t, sub]) => (
              <label key={v}>
                <input type="radio" name="ca-care" checked={draft.careHow === v} onChange={() => change((d) => ({ ...d, careHow: v }))} />
                <span>
                  {t} {sub && <span className={tt.muted}>{sub}</span>}
                </span>
              </label>
            ))}
          </fieldset>
          {draft.careHow !== 'none' && sidesIn(draft, draft.care).length > 1 && <p className={tt.warnText}>{sidesIn(draft, draft.care).map((s) => SIDE_NAME[s]).join('과 ')} 학생이 섞여 있어, 같은 쪽 학생끼리만 맞춥니다.</p>}
        </section>
        <div className={tt.ai}>
          <h3>✨ AI로 채우기</h3>
          <p style={{ margin: '6px 0 10px' }}>담임 선생님들이 적어 준 글을 읽어 1·2·3순위 칸에 나눠 넣습니다.</p>
          <button type="button" className={`${tt.btn} ${tt.aiBtn} ${tt.wide}`} onClick={p.toAi}>
            코파일럿이나 클로드 쓰기
          </button>
        </div>
        {p.next}
      </div>
      {open === 'care' && (
        <PickStudents
          draft={draft}
          title="따로 챙길 학생 고르기"
          hint="이 표시는 이 화면에서만 보이고 엑셀과 AI에는 나가지 않습니다."
          start={draft.care}
          min={0}
          ok="고르기"
          close={() => setOpen(undefined)}
          done={(ks) => {
            change((d) => ({ ...d, care: ks }));
            setOpen(undefined);
          }}
        />
      )}
      {open && open !== 'care' && (
        <PickStudents
          draft={draft}
          title={`${open.r}순위 ${RANK_NAME[open.r]}`}
          hint={open.r === 3 ? '같은 반에 둘 학생을 두 명 이상 고릅니다.' : '서로 분리할 학생을 두 명 이상 고릅니다. ' + (open.r === 1 ? '고른 학생은 모두 서로 다른 반이 됩니다.' : '되도록 서로 다른 반이 되게 맞춥니다.')}
          start={open.i === undefined ? [] : draft.groups[open.r][open.i] || []}
          min={2}
          ok={open.i === undefined ? '넣기' : '고치기'}
          close={() => setOpen(undefined)}
          done={(ks) => {
            const { r, i } = open;
            change((d) => (i === undefined ? addGroup(d, r, ks) : setGroup(d, r, i, ks)));
            setOpen(undefined);
          }}
        />
      )}
    </div>
  );
}
