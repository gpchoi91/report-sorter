import * as React from 'react';
import { Label } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { PICK_HOURS, PICK_MINUTES, fitTime, joinTime, spokenTime, spokenTimeRo, splitTime, timeMinutes } from '../services/timePick';

/** 저장된 값을 고를 수 있는 값(10분 단위)으로: '07:35' → '07:30'(R11C-9) */
const onGrid = (v: string, fallback?: string): string => {
  const x = splitTime(v, fallback);
  return joinTime(x.h, x.m);
};

/**
 * 예약 시각 고르기(10회차 '안 A'): 시(00~23)·분(00·10·…·50) 드롭다운 두 개를 나란히 둔다.
 * 값은 'HH:MM' 하나로 주고받는다(예전에 저장한 값도 그대로 읽힘. 10분 단위가 아니면 보이는 값(앞 10분)으로 맞춰 알림, R11C-9).
 * min을 주면(오늘 예약) 그보다 이른 시·분은 고를 수 없고, 시를 바꿔 지난 시각이 되면 그 시의 첫 가능한 분으로 옮긴다.
 * min이 바뀌어 고른 값이 그보다 이르면(오후에 시험 날을 오늘로 고름 등) 저절로 min으로 옮기고 칸 아래에 알린다.
 * 사용자가 고른 값(picked)은 따로 쥐고 있어, min이 사라지면(날짜를 다시 내일로) 고른 값으로 돌아간다(R10X-9·R11U-1).
 */
export function TimePick(p: { label?: string; value: string; onChange: (v: string) => void; min?: string; disabled?: boolean; fallback?: string }): React.ReactElement {
  const id = React.useMemo(() => `tp${Math.random().toString(36).slice(2, 8)}`, []);
  /** 사용자가(또는 밖에서) 고른 값. min 때문에 옮긴 값이 아님 */
  const picked = React.useRef(onGrid(p.value, p.fallback));
  /** 이 칸이 onChange로 알린 마지막 값(밖에서 바꾼 값과 가르려고) */
  const emitted = React.useRef<string | undefined>(undefined);
  const seen = React.useRef(p.value);
  if (p.value !== seen.current) {
    seen.current = p.value;
    // 밖에서 값을 바꿨으면(처음 값 되돌리기 등) 그 값을 고른 값으로 본다
    if (p.value !== emitted.current) picked.current = onGrid(p.value, p.fallback);
  }
  const { h, m } = splitTime(p.value, p.fallback);
  const lo = p.min ? timeMinutes(p.min) : -1;
  const hourOff = (x: string): boolean => lo >= 0 && +x * 60 + 50 < lo;
  const minOff = (x: string): boolean => lo >= 0 && +h * 60 + +x < lo;
  const emit = (v: string): void => {
    emitted.current = v;
    p.onChange(v);
  };
  const set = (hh: string, mm: string): void => {
    const v = fitTime(joinTime(hh, mm), p.min);
    picked.current = v;
    emit(v);
  };
  // 보여야 할 값: 고른 값을 min에 맞춘 것(칸이 꺼져 있으면 건드리지 않음)
  const want = p.disabled ? undefined : fitTime(picked.current, p.min);
  React.useEffect(() => {
    if (want !== undefined && want !== p.value) emit(want);
  }, [want, p.value]);
  const moved = !p.disabled && !!p.min && want !== picked.current;
  return (
    <div>
      {p.label && (
        <Label id={`${id}-l`} htmlFor={`${id}-h`}>
          {p.label}
        </Label>
      )}
      <span className={styles.timePick} role="group" aria-labelledby={p.label ? `${id}-l` : undefined}>
        <select id={`${id}-h`} className={styles.timePickSel} aria-label="시" value={h} disabled={p.disabled} onChange={(e) => set(e.target.value, m)}>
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
      {moved && (
        <div className={styles.muted} role="status" style={{ fontSize: 12, marginTop: 2 }}>
          오늘은 {spokenTime(p.min || '')}부터 예약할 수 있어 {spokenTimeRo(want || '')} 맞췄습니다(다른 날을 고르면 {spokenTimeRo(picked.current)} 돌아갑니다).
        </div>
      )}
    </div>
  );
}
