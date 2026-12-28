import * as React from 'react';
import { FocusTrapZone } from '@fluentui/react';
import css from './ClassAssign.module.scss';
import tt from './TtMake.module.scss';
import { ICaDraft, ICaStudent, RANKS, SIDES, SIDE_NAME, Side, byKey, pairsOf, shownName, sideOf } from '../services/classAssign';

/** 반 배정 화면들이 함께 쓰는 작은 부품 */
export type CaChange = (fn: (d: ICaDraft) => ICaDraft) => void;
export type CaAsk = (message: string, okText?: string, opts?: { cancelText?: string; title?: string; danger?: boolean; safe?: boolean; onDismiss?: () => void }) => Promise<boolean>;

export const SideTag = ({ s }: { s: Side }): React.ReactElement => <span className={`${css.tag} ${s === 'g' ? css.tagG : s === 's' ? css.tagS : css.tagJ}`}>{SIDE_NAME[s]}</span>;
export const point = (x: number | undefined, n = 1): string => (x === undefined ? '-' : x.toFixed(n));
/** 등급이나 석차는 차이가 작아 두 자리까지, 점수는 한 자리까지 보인다 */
export const fine = (d: ICaDraft): number => (d.low ? 2 : 1);
export const gapText = (d: ICaDraft, x: number | undefined): string => (x === undefined ? '점수 없음' : `${point(x, fine(d))}${d.low ? '' : '점'}`);
export const edge = (d: ICaDraft, x: number | undefined): string => (x === undefined ? '-' : d.low ? point(x) : String(Math.round(x)));
/** 학생을 바꿔 넣으면서 사라진 쌍 */
export function brokenOff(a: ICaDraft, b: ICaDraft): string[] {
  const m = byKey(a);
  const has = byKey(b);
  const care = a.care.filter((k) => m[k] && !has[k]).map((k) => `따로 챙길 학생 ${shownName(a, m[k])}`);
  // 직업반 명단으로 간 학생은 따로 정한 것이 아니고, 명단에서 다시 묻는다
  const listed = (s: ICaStudent): boolean => s.side === 'j' && !!a.job && a.job.rows.some((r) => r.name.replace(/\s/g, '') === s.name.replace(/\s/g, ''));
  const own = a.list.filter((s) => s.own && !has[s.k] && !listed(s)).map((s) => `${s.side ? SIDE_NAME[s.side] : '한쪽'}으로 따로 정한 학생 ${shownName(a, s)}`);
  return RANKS.reduce((l: string[], r) => l.concat(pairsOf(a.groups[r]).filter(([x, y]) => (!has[x] || !has[y]) && m[x] && m[y]).map(([x, y]) => `${r}순위 ${shownName(a, m[x])}, ${shownName(a, m[y])}`)), []).concat(care, own);
}
/** 엑셀에 적힌 그대로의 점수 */
export const score = (x: number | undefined): string => (x === undefined ? '' : String(x));

/** 앱 색을 그대로 쓰는 창(어두운 테마까지). Esc로 닫힌다 */
export function Win(p: { title: string; /** 고른 것이 있으면 창 밖을 눌러도 닫지 않는다 */ hold?: boolean; onClose: () => void; children: React.ReactNode; foot?: React.ReactNode }): React.ReactElement {
  const id = React.useId();
  const was = React.useRef<Element | null>(typeof document === 'undefined' ? null : document.activeElement);
  const box = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    if (box.current) box.current.focus();
    const back = was.current;
    return () => {
      if (back && (back as HTMLElement).focus && document.contains(back)) (back as HTMLElement).focus();
    };
  }, []);
  return (
    <div className={css.veil} onMouseDown={(e) => e.target === e.currentTarget && !p.hold && p.onClose()}>
      <FocusTrapZone disableFirstFocus style={{ display: 'contents' }}>
        <div
          ref={box}
          role="dialog"
          aria-modal="true"
          aria-labelledby={id}
          tabIndex={-1}
          className={css.win}
          onKeyDown={(e) => {
            if (e.key !== 'Escape') return;
            e.stopPropagation();
            p.onClose();
          }}
        >
          <h3 id={id}>{p.title}</h3>
          <div className={css.winBody}>{p.children}</div>
          {p.foot && <div className={tt.line}>{p.foot}</div>}
        </div>
      </FocusTrapZone>
    </div>
  );
}

/** 학생 고르기 창: 이름을 눌러 고른다. min명이 되어야 넣을 수 있다 */
export function PickStudents(p: { draft: ICaDraft; title: string; hint: string; start: string[]; min: number; ok: string; done: (ks: string[]) => void; close: () => void }): React.ReactElement {
  const { draft } = p;
  const m = byKey(draft);
  const used = SIDES.filter((s) => sideOf(draft, s).length > 0);
  const first = m[p.start[0]];
  const [side, setSide] = React.useState<Side>((first && first.side) || used[0] || 'g');
  const [on, setOn] = React.useState<string[]>(p.start.filter((k) => !!m[k]));
  const [find, setFind] = React.useState('');
  const q = find.replace(/\s/g, '');
  const hit = (s: ICaStudent): boolean => !q || s.name.replace(/\s/g, '').indexOf(q) >= 0 || (s.id || s.exam || '').indexOf(q) >= 0;
  // 찾을 때는 일반반과 과중반을 함께 보여 준다
  // 아직 어느 쪽도 아닌 학생은 이름으로 찾거나, 아무도 나누지 않았을 때 보인다
  const l = (q || !used.length ? draft.list : sideOf(draft, side)).filter(hit);
  const free = draft.list.filter((s) => !s.side).length;
  const same = on.length === p.start.length && on.every((k) => p.start.indexOf(k) >= 0);
  const flip = (k: string): void => setOn((x) => (x.indexOf(k) >= 0 ? x.filter((y) => y !== k) : x.concat(k)));
  return (
    <Win
      title={p.title}
      onClose={p.close}
      hold={!same}
      foot={
        <>
          <button type="button" className={`${tt.btn} ${tt.pri}`} disabled={on.length < p.min} onClick={() => p.done(on)}>
            {p.ok}
          </button>
          <button type="button" className={tt.btn} onClick={p.close}>
            취소
          </button>
          {on.length < p.min && <span className={tt.muted}>{p.min - on.length}명 더 골라 주세요.</span>}
        </>
      }
    >
      <p style={{ margin: '0 0 10px' }}>{p.hint}</p>
      {free > 0 && <p className={tt.warnText}>일반반도 과중반도 아닌 학생이 {free}명 있습니다. ‘학생과 성적’에서 반 범위를 먼저 고르면 나뉘어 보입니다.{used.length > 0 ? ' 지금은 이름으로 찾으면 나옵니다.' : ''}</p>}
      <div className={tt.line} style={{ marginBottom: 10 }}>
        <input type="text" aria-label="이름이나 학번으로 찾기" placeholder="이름이나 학번으로 찾기" value={find} onChange={(e) => setFind(e.target.value)} style={{ flex: '1 1 180px' }} />
        {used.length > 1 && !q && (
          <span className={tt.seg}>
            {used.map((s) => (
              <button key={s} type="button" aria-pressed={s === side} onClick={() => setSide(s)}>
                {SIDE_NAME[s]}
              </button>
            ))}
          </span>
        )}
      </div>
      {/* 자리를 늘 비워 둔다: 한 명을 누를 때 아래 목록이 밀려 다른 학생을 누르지 않게 */}
      <div className={css.chips} style={{ margin: '0 0 12px', minHeight: 39, alignItems: 'center' }}>
        {!on.length && <span className={tt.muted}>고른 학생이 여기에 나옵니다.</span>}
        {on.map((k) => (
          <span key={k} className={`${css.chip} ${css.chip4}`}>
            <button type="button" onClick={() => flip(k)} aria-label={`${shownName(draft, m[k])} 빼기`}>
              {m[k].side && <SideTag s={m[k].side!} />}
              {shownName(draft, m[k])} ✕
            </button>
          </span>
        ))}
      </div>
      <div className={css.people}>
        {l.map((s) => (
          <button key={s.k} type="button" aria-pressed={on.indexOf(s.k) >= 0} onClick={() => flip(s.k)}>
            {s.name}
            <small>
              {s.id || s.exam || ''}
              {q && s.side ? ` ${SIDE_NAME[s.side]}` : ''}
            </small>
          </button>
        ))}
      </div>
      {!l.length && <p className={tt.muted}>찾는 학생이 없습니다.</p>}
    </Win>
  );
}
