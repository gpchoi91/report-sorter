import * as React from 'react';
import { Label } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { PICK_HOURS, PICK_MINUTES, fitTime, joinTime, splitTime, timeMinutes } from '../services/timePick';

/**
 * 예약 시각 고르기(10회차 '안 A'): 시(00~23)·분(00·10·…·50) 드롭다운 두 개를 나란히 둔다.
 * 값은 'HH:MM' 하나로 주고받는다(예전에 저장한 값도 그대로 읽힘).
 * min을 주면(오늘 예약) 그보다 이른 시·분은 고를 수 없고, 시를 바꿔 지난 시각이 되면 그 시의 첫 가능한 분으로 옮긴다.
 * min이 바뀌어 지금 값이 그보다 이르면(오후에 시험 날을 오늘로 고름 등) 저절로 min으로 옮긴다(R10X-9).
 */
export function TimePick(p: { label?: string; value: string; onChange: (v: string) => void; min?: string; disabled?: boolean; fallback?: string }): React.ReactElement {
  const id = React.useMemo(() => `tp${Math.random().toString(36).slice(2, 8)}`, []);
  const { h, m } = splitTime(p.value, p.fallback);
  const lo = p.min ? timeMinutes(p.min) : -1;
  const hourOff = (x: string): boolean => lo >= 0 && +x * 60 + 50 < lo;
  const minOff = (x: string): boolean => lo >= 0 && +h * 60 + +x < lo;
  const set = (hh: string, mm: string): void => p.onChange(fitTime(joinTime(hh, mm), p.min));
  // min이 바뀌어(날짜가 오늘이 되거나 시간이 흘러) 지금 값이 고를 수 없는 시각이 되면 고를 수 있는 첫 시각으로 옮긴다(R10X-9)
  const cur = joinTime(h, m);
  const fit = fitTime(cur, p.min);
  React.useEffect(() => {
    if (!p.disabled && fit !== cur) p.onChange(fit);
  }, [p.min, p.disabled, fit, cur]);
  return (
    <div>
      {p.label && <Label id={`${id}-l`}>{p.label}</Label>}
      <span className={styles.timePick} role="group" aria-labelledby={p.label ? `${id}-l` : undefined}>
        <select className={styles.timePickSel} aria-label="시" value={h} disabled={p.disabled} onChange={(e) => set(e.target.value, m)}>
          {PICK_HOURS.map((x) => (
            <option key={x} value={x} disabled={hourOff(x)}>
              {x}
            </option>
          ))}
        </select>
        <span aria-hidden>시</span>
        <select className={styles.timePickSel} aria-label="분" value={m} disabled={p.disabled} onChange={(e) => set(h, e.target.value)}>
          {PICK_MINUTES.map((x) => (
            <option key={x} value={x} disabled={minOff(x)}>
              {x}
            </option>
          ))}
        </select>
        <span aria-hidden>분</span>
      </span>
    </div>
  );
}
