import * as React from 'react';
import { DefaultButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IDutyCount, IDutyKind, IDutySlot, dutyCounts, planFromRows, schoolYearRange, sk } from '../services/duty';
import { buildPlanSheet, readPlanRows } from '../services/dutyBook';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { audit } from '../services/audit';
import { Segment } from './LookupView';

/** 날짜 → '지도/자리' → 이름('' = 비움) */
export type Draft = { [date: string]: { [key: string]: string } };

interface IPlanProps {
  kind: IDutyKind;
  slots: IDutySlot[];
  /** 'YYYY-MM' */
  month: string;
  /** 표에 보이는 이 달 날짜 */
  dates: string[];
  /** 지금 값(저장 전 고친 칸 포함) / 저장된 값 */
  val: (date: string, key: string) => string;
  cur: (date: string, key: string) => string;
  unknown: (name: string) => boolean;
  known: string[];
  busy: boolean;
  ask: (text: string, ok: string) => Promise<boolean>;
  /** 표(저장 전)에 칸 넣기 */
  onFill: (fill: Draft) => void;
  onMsg: (m: { ok: boolean; text: string }) => void;
  showCounts: boolean;
  onToggleCounts: () => void;
}

/** 당번 정하기: 엑셀 양식 받기·올리기·이 달 모두 지우기·횟수 보기 단추 */
export function PlanExcelTools(p: IPlanProps): React.ReactElement {
  const { kind, slots, month, dates, val, cur } = p;
  const fileRef = React.useRef<HTMLInputElement>(null);
  const keys = slots.map((s) => sk(kind.key, s.name));
  const [y, m] = month.split('-');
  const mon = Number(m);
  const from = dates[0] || `${month}-01`;
  const to = `${month}-31`;
  const filled = dates.reduce((n, d) => n + keys.filter((k) => !!val(d, k).trim()).length, 0);
  const title = `${y}년 ${mon}월 ${kind.name} 당번 입력 양식`;

  const download = async (): Promise<void> => {
    const buf = await buildPlanSheet({ title, kind, slots, dates, value: (d, slot) => val(d, sk(kind.key, slot)), names: p.known });
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${title}.xlsx`);
    audit('duty', '당번 입력 양식 내려받기');
  };

  const clearAll = async (): Promise<void> => {
    if (!filled) return;
    if (!(await p.ask(`${y}년 ${mon}월 ${kind.name} 당번 ${filled}칸을 모두 비울까요?\n표에서만 비우고, 저장을 눌러야 엑셀에 반영됩니다(되돌리기로 취소).`, '모두 지우기'))) return;
    const fill: Draft = {};
    dates.forEach((d) => keys.forEach((k) => val(d, k).trim() && (fill[d] = { ...(fill[d] || {}), [k]: '' })));
    p.onFill(fill);
    p.onMsg({ ok: true, text: `${filled}칸을 비웠습니다. 저장을 눌러야 엑셀에 반영됩니다.` });
  };

  const upload = async (f: File): Promise<void> => {
    try {
      const r = planFromRows(await readPlanRows(await f.arrayBuffer()), slots.map((x) => x.name));
      const inMonth = Object.keys(r.cells).filter((d) => d >= from && d <= to);
      const outside = Object.keys(r.cells).length - inMonth.length;
      if (!inMonth.length) {
        p.onMsg({
          ok: false,
          text: outside
            ? `엑셀의 날짜가 ${mon}월이 아닙니다. 맞는 달로 넘어가서 다시 올려 주세요.`
            : `엑셀에서 '날짜' 머리글과 자리(${slots.map((x) => x.name).join(', ')}) 열을 찾지 못했습니다. '엑셀 양식 받기'로 받은 파일에 적어 올려 주세요.`
        });
        return;
      }
      let n = 0;
      const odd: string[] = [];
      const fill: Draft = {};
      inMonth.forEach((d) =>
        Object.keys(r.cells[d]).forEach((slot) => {
          const v = r.cells[d][slot];
          const k = sk(kind.key, slot);
          fill[d] = { ...(fill[d] || {}), [k]: v };
          if (v !== cur(d, k)) n++;
          if (p.unknown(v) && odd.indexOf(v) < 0) odd.push(v);
        })
      );
      p.onFill(fill);
      audit('duty', '당번 엑셀 올리기', n);
      const notes = [
        r.missing.length ? `엑셀에 없는 자리: ${r.missing.join(', ')}(그 자리는 그대로)` : '',
        r.extra.length ? `이 지도에 없는 열은 건너뜀: ${r.extra.join(', ')}` : '',
        outside ? `${mon}월이 아닌 날짜 ${outside}줄은 건너뜀` : '',
        r.badDates ? `날짜를 못 읽은 줄 ${r.badDates}개는 건너뜀` : '',
        odd.length ? `선생님 명단에 없는 이름(빨간 칸): ${odd.join(', ')}` : ''
      ].filter((x) => !!x);
      p.onMsg({ ok: !odd.length, text: `엑셀에서 바뀐 ${n}칸을 표에 넣었습니다. 확인하고 저장을 누르세요.${notes.length ? ` · ${notes.join(' · ')}` : ''}` });
    } catch (e) {
      p.onMsg({ ok: false, text: `엑셀을 읽지 못했습니다: ${(e as Error).message}` });
    }
  };

  return (
    <>
      <div className={styles.ccSummary}>
        <DefaultButton iconProps={{ iconName: 'Download' }} text="엑셀 양식 받기" disabled={!slots.length} onClick={download} title="이 달 날짜와 자리가 적힌 엑셀(지금 적힌 이름 포함)을 받습니다" />
        <DefaultButton
          iconProps={{ iconName: 'Upload' }}
          text="엑셀 올리기"
          disabled={!slots.length || p.busy}
          onClick={() => fileRef.current && fileRef.current.click()}
          title="이름을 채운 양식을 올리면 표에 들어갑니다(저장 전 확인)"
        />
        <input
          ref={fileRef}
          type="file"
          accept=".xlsx"
          style={{ display: 'none' }}
          onChange={(e) => {
            const f = e.target.files && e.target.files[0];
            e.target.value = '';
            if (f) upload(f).catch(() => undefined);
          }}
        />
        <DefaultButton iconProps={{ iconName: 'EraseTool' }} text={`이 달 모두 지우기${filled ? ` (${filled}칸)` : ''}`} disabled={!filled || p.busy} onClick={clearAll} />
        <DefaultButton iconProps={{ iconName: 'BarChartVertical' }} text={p.showCounts ? '선생님별 횟수 닫기' : '선생님별 횟수'} onClick={p.onToggleCounts} />
      </div>
      <p className={styles.muted} style={{ margin: '4px 0' }}>
        쉬는 날은 비워 두세요. 칸에 이름을 적거나 목록에서 고릅니다. 엑셀로 채우려면 <b>엑셀 양식 받기</b> → 이름 적기 → <b>엑셀 올리기</b> → 확인 후 <b>저장</b>.
      </p>
    </>
  );
}

/** 선생님별 당번 횟수(이 달·학년도 전체). allDates = 당번표의 모든 날짜 + 저장 전 고친 날짜 */
export function CountPanel(p: { kind: IDutyKind; slots: IDutySlot[]; month: string; allDates: string[]; val: (d: string, k: string) => string; known: string[]; dirty: boolean }): React.ReactElement {
  const [order, setOrder] = React.useState<'few' | 'name'>('few');
  const sy = schoolYearRange(p.month);
  const keys = p.slots.map((s) => sk(p.kind.key, s.name));
  const cells: { date: string; name: string }[] = [];
  p.allDates.filter((d, i) => d >= sy.from && d <= sy.to && p.allDates.indexOf(d) === i).forEach((d) => keys.forEach((k) => cells.push({ date: d, name: p.val(d, k) })));
  const counts: IDutyCount[] = dutyCounts(cells, p.known, { from: `${p.month}-01`, to: `${p.month}-31` });
  const list = order === 'few' ? counts : counts.slice().sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  const max = Math.max(1, ...counts.map((c) => c.year));
  const zero = counts.filter((c) => !c.year).length;
  const mon = Number(p.month.split('-')[1]);
  return (
    <div className={`${styles.section} ${styles.dutyCountPanel}`}>
      <div className={styles.ccSummary} style={{ marginTop: 0 }}>
        <h3 className={styles.h3} style={{ margin: 0 }}>
          📊 {p.kind.name} 선생님별 횟수
        </h3>
        <Segment items={[{ key: 'few', text: '적게 선 순' }, { key: 'name', text: '가나다순' }]} value={order} onChange={(v) => setOrder(v as 'few' | 'name')} />
      </div>
      <p className={styles.muted} style={{ margin: '4px 0 8px' }}>
        {mon}월 · {sy.label} 전체(3월~) 횟수입니다.{p.dirty ? ' 저장 전 고친 칸까지 셉니다.' : ''}
        {zero > 0 && ` 아직 한 번도 안 선 선생님 ${zero}명.`}
      </p>
      <div className={styles.dutyCountGrid}>
        {list.map((c) => (
          <div key={c.name} className={`${styles.dutyCount} ${!c.year ? styles.dutyCountZero : ''}`}>
            <span className={styles.dutyCountName}>{c.name}</span>
            <span className={styles.dutyCountNum}>
              {mon}월 <b>{c.month}</b> · 전체 <b>{c.year}</b>
            </span>
            <span className={styles.dutyCountBar} style={{ width: `${(c.year / max) * 100}%`, background: p.kind.color }} />
          </div>
        ))}
      </div>
    </div>
  );
}
