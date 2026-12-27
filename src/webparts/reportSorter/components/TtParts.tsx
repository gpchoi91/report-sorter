import * as React from 'react';
import css from './TtMake.module.scss';
import { DAYS } from '../services/schedule';
import { ITtDraft, ITtJob, isBlk, isJoin, pairsOf, rangeText, slotKey } from '../services/ttMake';
import { BlockBadge } from './LookupView';

/** 시간표 짜기 화면들이 함께 쓰는 작은 부품 */
export type TtChange = (fn: (d: ITtDraft) => ITtDraft) => void;

/** 맡은 수업 한 줄 */
export function JobChip({ j }: { j: ITtJob }): React.ReactElement {
  return (
    <span className={`${css.chip} ${isBlk(j) ? css.chipBlk : ''}`}>
      <b>
        {j.g}학년 {j.sub}
      </b>
      {isBlk(j) ? j.blk.map((b) => <BlockBadge key={b} block={b} />) : j.cls.length ? ` ${rangeText(j.cls)}반` : ' 반을 고르세요'} {isJoin(j) ? `합반 ${j.h}시간` : `${j.h}시간씩`}
      {pairsOf(j) > 0 && ` · 이어서 ${pairsOf(j)}번`}
    </span>
  );
}

export function Num(props: { value: number; min: number; max: number; label: string; onChange: (n: number) => void }): React.ReactElement {
  const { value, min, max, label } = props;
  return (
    <span className={css.num} role="group" aria-label={`${label} ${value}`}>
      <button type="button" aria-label={`${label} 줄이기`} disabled={value <= min} onClick={() => props.onChange(value - 1)}>
        −
      </button>
      <b>{value}</b>
      <button type="button" aria-label={`${label} 늘리기`} disabled={value >= max} onClick={() => props.onChange(value + 1)}>
        +
      </button>
    </span>
  );
}

export function Switch(props: { on: boolean; label: string; onChange: (on: boolean) => void }): React.ReactElement {
  return <button type="button" role="switch" aria-checked={props.on} aria-label={props.label} className={css.switch} onClick={() => props.onChange(!props.on)} />;
}

export function Seg<T extends string | number>(props: { items: { key: T; text: string }[]; value: T; onChange: (v: T) => void }): React.ReactElement {
  return (
    <span className={css.seg}>
      {props.items.map((i) => (
        <button key={String(i.key)} type="button" aria-pressed={i.key === props.value} onClick={() => props.onChange(i.key)}>
          {i.text}
        </button>
      ))}
    </span>
  );
}

/** 여러 개 고르기(반·묶음·학년) */
export function Pick<T extends string | number>(props: { items: { key: T; text: string }[]; value: T[]; onChange: (v: T[]) => void; label: string }): React.ReactElement {
  return (
    <span className={css.pick} role="group" aria-label={props.label}>
      {props.items.map((i) => {
        const on = props.value.indexOf(i.key) >= 0;
        return (
          <button key={String(i.key)} type="button" aria-pressed={on} onClick={() => props.onChange(on ? props.value.filter((x) => x !== i.key) : props.value.concat(i.key))}>
            {i.text}
          </button>
        );
      })}
    </span>
  );
}

export interface IWeekCell {
  /** 칸 모양(css 클래스) */
  tone?: string;
  body?: React.ReactNode;
  label?: string;
  pressed?: boolean;
  onClick?: () => void;
  onDrag?: () => void;
  onDrop?: () => void;
}
/** 월~금 × 교시 표. 없는 교시는 회색으로 비워 둔다 */
export function Week(props: { draft: ITtDraft; size?: 'big' | 'small'; cell: (slot: string) => IWeekCell }): React.ReactElement {
  const { draft } = props;
  const max = Math.max(1, ...draft.periods);
  return (
    <div className={css.scroll}>
      <div className={`${css.week} ${props.size === 'big' ? css.weekBig : props.size === 'small' ? css.weekSmall : ''}`}>
        <span />
        {DAYS.map((d) => (
          <div key={d} className={css.wh}>
            {d}
          </div>
        ))}
        {Array.from({ length: max }, (_, i) => i + 1).map((p) => (
          <React.Fragment key={p}>
            <div className={css.wp}>{p}교시</div>
            {DAYS.map((_, q) => {
              if (p > draft.periods[q]) return <div key={q} className={`${css.wc} ${css.wOff}`} />;
              const c = props.cell(slotKey(q, p));
              const cls = `${css.wc} ${c.tone || ''}`;
              if (!c.onClick)
                return (
                  <div key={q} className={cls} title={c.label}>
                    {c.body}
                  </div>
                );
              return (
                <button
                  key={q}
                  type="button"
                  className={cls}
                  aria-label={c.label}
                  aria-pressed={c.pressed}
                  onClick={c.onClick}
                  draggable={!!c.onDrag}
                  onDragStart={c.onDrag && ((e) => {
                    e.dataTransfer.setData('text/plain', slotKey(q, p));
                    e.dataTransfer.effectAllowed = 'move';
                    c.onDrag!();
                  })}
                  onDragOver={c.onDrop && ((e) => e.preventDefault())}
                  onDrop={c.onDrop && ((e) => {
                    e.preventDefault();
                    c.onDrop!();
                  })}
                >
                  {c.body}
                </button>
              );
            })}
          </React.Fragment>
        ))}
      </div>
    </div>
  );
}
