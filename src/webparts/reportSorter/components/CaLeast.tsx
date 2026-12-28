import * as React from 'react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { ICaOffer } from '../services/caLeast';
import { ICaDraft, Pair, byKey, oneClass, pairKey, shownName, stops } from '../services/classAssign';
import { SideTag, Win } from './CaParts';

export interface ILeast {
  draft: ICaDraft;
  list: ICaOffer[];
  sure: boolean;
  /** 안 된다고 한 쌍을 모두 빼고는 방법이 없음 */
  blocked: boolean;
  /** 담당자가 '이 둘은 안 돼요'라고 한 쌍 */
  never: Pair[];
}
/**
 * 1순위를 모두 지킬 수 없을 때(사용자 2026-12-28): 가장 적게 어기는 안을 이름과 새 반으로 보여 주고 담당자가 고른다.
 * 고르기 전에는 이 창에만 있고, 저장되거나 엑셀로 나가지 않는다.
 */
export function CaLeast(p: ILeast & { busy: boolean; again: (never: Pair[]) => void; choose: (o: ICaOffer) => void; edit: () => void; close: () => void }): React.ReactElement {
  const { draft, list, never } = p;
  const m = byKey(draft);
  const name = (k: string): string => (m[k] ? shownName(draft, m[k]) : '');
  const side = (x: Pair): 'g' | 's' | 'j' => m[x[0]].side!;
  /** 한 반뿐인 쪽(직업반)이라 고를 수 없는 쌍 */
  const forced = (x: Pair): boolean => oneClass(draft, side(x));
  const base = list.length ? list[0].pairs.filter(forced) : [];
  const only = list.length > 0 && list.every((o) => o.pairs.every(forced));
  const [on, setOn] = React.useState<number | undefined>();
  const top = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    setOn(undefined);
    // 누른 단추가 사라지면 창으로 초점을 돌려 놓는다(Esc와 화면 읽기가 이어지게)
    const box = top.current && (top.current.closest('[role="dialog"]') as HTMLElement | null);
    if (box && !box.contains(document.activeElement)) box.focus();
  }, [list]);
  const why = stops(draft).filter((x) => x.kind === 'clique' && !(x.side && oneClass(draft, x.side)));
  const pick = only ? list[0] : on === undefined ? undefined : list[on];
  return (
    <Win
      title="1순위를 모두 지킬 수는 없습니다"
      hold
      onClose={p.close}
      foot={
        <>
          <button type="button" className={`${tt.btn} ${tt.pri}`} disabled={!pick || p.busy} onClick={() => pick && p.choose(pick)}>
            {only ? '확인했습니다. 이대로 나누기' : '고른 안으로 나누기'}
          </button>
          <button type="button" className={tt.btn} onClick={p.edit}>
            1순위 직접 고치기
          </button>
          <button type="button" className={`${tt.btn} ${tt.push}`} onClick={p.close}>
            닫기
          </button>
        </>
      }
    >
      <div ref={top} />
      {why.map((x) => (
        <p key={x.side} style={{ margin: '0 0 6px' }}>
          {x.text}.
        </p>
      ))}
      {!only && !why.length && <p style={{ margin: '0 0 6px' }}>1순위가 서로 얽혀 있어 모두 다른 반에 넣을 수 없습니다.</p>}
      {base.length > 0 && (
        <div className={css.bad}>
          <div className={css.head}>
            <b>한 반이라 분리할 수 없는 1순위</b>
          </div>
          <ul className={css.pairs}>
            {base.map((x) => (
              <li key={pairKey(x[0], x[1])}>
                <span>
                  <SideTag s={side(x)} />{' '}
                  <b>
                    {name(x[0])}, {name(x[1])}
                  </b>{' '}
                  같은 {list[0].at.auto[x[0]]}반
                </span>
              </li>
            ))}
          </ul>
        </div>
      )}
      {!only && (
        <>
          {list.length > 0 && (
            <p style={{ margin: '12px 0 10px' }}>
              {never.length > 0 ? '안 된다고 하신 쌍을 빼고, ' : ''}
              {p.sure ? '1순위를 가장 적게 어기는 안입니다.' : '찾은 것 가운데 1순위를 가장 적게 어기는 안입니다.'} 어쩔 수 없이 같은 반이 되는 학생을 보고 하나를 골라 주세요. <b>고르기 전에는 저장되지도, 엑셀로 나가지도 않습니다.</b>
            </p>
          )}
          {!list.length && (
            <p className={tt.warnText} role="alert">
              {p.blocked ? '안 된다고 하신 쌍을 모두 빼고는 나눌 방법이 없습니다.' : '안 된다고 하신 쌍을 빼고 나눌 수 있는 안을 찾지 못했습니다.'} 안 되는 쌍을 하나 지우거나 1순위를 직접 고쳐 주세요.
            </p>
          )}
          {never.length > 0 && (
            <div className={css.chips} style={{ margin: '0 0 12px' }}>
              {never.map((x) => (
                <span key={pairKey(x[0], x[1])} className={`${css.chip} ${css.chip1}`}>
                  <span style={{ padding: '7px 4px 7px 11px' }}>
                    안 됨: {name(x[0])}, {name(x[1])}
                  </span>
                  <button type="button" disabled={p.busy} aria-label={`안 됨 ${name(x[0])}, ${name(x[1])} 지우기`} onClick={() => p.again(never.filter((y) => y !== x))}>
                    ✕
                  </button>
                </span>
              ))}
            </div>
          )}
          <div role="radiogroup" aria-label="1순위를 가장 적게 어기는 안" className={css.offers} aria-busy={p.busy}>
            {list.map((o, i) => {
              const l = o.pairs.filter((x) => !forced(x));
              return (
                <div key={i} className={`${css.offer} ${on === i ? css.offerOn : ''}`}>
                  <label>
                    <input type="radio" name="ca-least" checked={on === i} disabled={p.busy} onChange={() => setOn(i)} />
                    <b>
                      {i + 1}안. {l.length}쌍이 같은 반
                    </b>
                  </label>
                  <ul className={css.pairs}>
                    {l.map((x) => (
                      <li key={pairKey(x[0], x[1])}>
                        <span>
                          <SideTag s={side(x)} />{' '}
                          <b>
                            {name(x[0])}, {name(x[1])}
                          </b>{' '}
                          {o.at.auto[x[0]] === o.at.auto[x[1]] ? `같은 ${o.at.auto[x[0]]}반` : '같은 반이 될 수 있음'}
                        </span>
                        <button type="button" className={tt.text} disabled={p.busy} aria-label={`${name(x[0])}, ${name(x[1])}: 이 둘은 안 돼요`} onClick={() => p.again(never.concat([x]))}>
                          이 둘은 안 돼요
                        </button>
                      </li>
                    ))}
                  </ul>
                </div>
              );
            })}
          </div>
          {p.busy && (
            <p className={tt.muted} role="status" style={{ margin: '10px 0 0' }}>
              다른 안을 찾는 중입니다...
            </p>
          )}
          {list.length > 0 && (
            <p className={tt.muted} style={{ margin: '10px 0 0' }}>
              새 반은 자동 맞춤 결과입니다. 다른 방법을 고르면 반 번호는 달라질 수 있습니다. 꼭 분리해야 하는 쌍이 보이면 '이 둘은 안 돼요'를 눌러 다른 안을 찾으세요. 고른 쌍만 예외가 되고 나머지 1순위는 그대로 지킵니다.
            </p>
          )}
        </>
      )}
    </Win>
  );
}
