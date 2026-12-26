import * as React from 'react';
import { DefaultButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IDutyCount, IDutyKind, IDutySlot, dutyCounts, monthRange, planFromRows, schoolYearRange, shiftMonth, sk } from '../services/duty';
import { friendlyError } from '../services/graph';
import { buildPlanSheet, readPlanRows } from '../services/dutyBook';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { audit } from '../services/audit';
import { Segment } from './LookupView';
import { INeisEvent, INeisSettings, hasNeis, loadSchoolEvents } from '../services/neis';
import { ICalEvent, ISchoolCalSettings, directCalendarKey, hasCalendar, loadCalendarEvents } from '../services/schoolCal';
import { OffKind, WORK_DAY } from '../services/holidays';

/** 그 달 NEIS 학사일정(인증키가 있을 때만). 하루 동안 이 기기에 캐시 */
export function useNeisEvents(
  neis: INeisSettings | undefined,
  cal: ISchoolCalSettings | undefined,
  from: string,
  to: string,
  stored?: () => Promise<ICalEvent[] | undefined>
): { ev: { [date: string]: INeisEvent }; msg?: string } {
  const [st, setSt] = React.useState<{ ev: { [date: string]: INeisEvent }; msg?: string }>({ ev: {} });
  const key = `${neis && neis.key}|${cal && cal.url}|${cal && cal.file}|${directCalendarKey()}`;
  React.useEffect(() => {
    if (!hasCalendar(neis, cal)) {
      setSt({ ev: {} });
      return undefined;
    }
    let alive = true;
    setSt({ ev: {}, msg: '학사일정 불러오는 중…' });
    loadCalendarEvents(neis, cal, from, to, stored)
      .then((r) => alive && setSt({ ev: r.ev, msg: r.warn.length ? `학사일정 일부를 불러오지 못했습니다: ${r.warn.join(' ')}` : undefined }))
      .catch((e) => alive && setSt({ ev: {}, msg: `학사일정을 불러오지 못했습니다: ${friendlyError(e)}` }));
    return () => {
      alive = false;
    };
  }, [key, from, to]);
  return st;
}

/** NEIS가 답하지 않아도 예약이 멈추지 않게 기다리는 시간(밀리초) */
const NEIS_WAIT_MS = 8000;

/**
 * 예약 알림에서 쉬는 날로 볼 NEIS 휴업일(재량휴업일·방학). 이번 달부터 반년치를 달 단위로 읽는다(하루 동안 이 기기에 캐시).
 * ready()를 부를 때 처음 읽고, 읽지 못하면 msg로 알리고 다음에 다시 읽는다(그동안은 공휴일·담당자가 정한 날로만)
 */
export function useNeisOff(neis: INeisSettings | undefined, today: string): { events: () => { [date: string]: INeisEvent }; ready: () => Promise<void>; msg?: string } {
  const events = React.useRef<{ [date: string]: INeisEvent }>({});
  const job = React.useRef<Promise<void> | undefined>();
  const [msg, setMsg] = React.useState<string | undefined>();
  const ready = (): Promise<void> => {
    if (!neis || !hasNeis(neis)) return Promise.resolve();
    if (!job.current) {
      const m = today.slice(0, 7);
      job.current = loadSchoolEvents(neis, monthRange(m).from, monthRange(shiftMonth(m, 6)).to).then(
        (ev) => {
          events.current = ev;
          setMsg(undefined);
        },
        (e) => {
          job.current = undefined;
          setMsg(`NEIS 휴업일을 읽지 못해 공휴일과 '당번 없는 날'로 정한 날만 쉬는 날로 봅니다(${friendlyError(e)}).`);
        }
      );
    }
    return Promise.race([job.current, new Promise<void>((resolve) => setTimeout(resolve, NEIS_WAIT_MS))]);
  };
  return { events: () => events.current, ready, msg };
}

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
  /** '엑셀 올리기' 바로 오른쪽에 둘 단추(이 달 표 엑셀로 받기) */
  afterUpload?: React.ReactNode;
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
    if (!(await p.ask(`${y}년 ${mon}월 ${kind.name} 당번 ${filled}칸을 모두 지울까요?\n• 표에서만 지웁니다. 저장을 눌러야 엑셀에 반영됩니다(되돌리기로 취소).`, '모두 지우기'))) return;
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
      p.onMsg({ ok: !odd.length, text: `엑셀에서 바뀐 ${n}칸을 표에 넣었습니다. 확인하고 저장을 눌러 주세요.${notes.length ? ` · ${notes.join(' · ')}` : ''}` });
    } catch (e) {
      p.onMsg({ ok: false, text: `엑셀을 읽지 못했습니다: ${friendlyError(e)}` });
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
        {p.afterUpload}
        <DefaultButton iconProps={{ iconName: 'EraseTool' }} text={`이 달 모두 지우기${filled ? ` (${filled}칸)` : ''}`} disabled={!filled || p.busy} onClick={clearAll} />
        <DefaultButton iconProps={{ iconName: 'BarChartVertical' }} text={p.showCounts ? '선생님별 횟수 닫기' : '선생님별 횟수'} onClick={p.onToggleCounts} />
      </div>
      <p className={styles.muted} style={{ margin: '4px 0' }}>
        쉬는 날은 비워 둡니다. 칸에 이름을 적거나 목록에서 고릅니다. 엑셀로 채우려면 <b>엑셀 양식 받기</b> → 이름 적기 → <b>엑셀 올리기</b> → 확인 후 <b>저장</b>.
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

/**
 * 당번 정하기 표의 비고 칸: 공휴일 이름, 담당자가 정한 '당번 없음' 날(개교기념일 등) 표시·고르기.
 * 공휴일은 고칠 수 없고, 다른 날은 '없음'으로 정하거나 되돌린다(settings.duty.offDays, 모든 지도에 적용).
 */
export function OffDayCell(p: {
  date: string;
  off: { kind: OffKind; note: string } | undefined;
  note: string;
  /** NEIS 학사일정 행사(당번 서는 날이어도 보여 줌) */
  event?: INeisEvent;
  /** 담당자가 '당번 서기'로 고른 날 */
  forcedWork?: boolean;
  busy: boolean;
  onSet: (date: string, note: string | undefined) => Promise<void>;
}): React.ReactElement {
  const [edit, setEdit] = React.useState<string | undefined>();
  const [saving, setSaving] = React.useState(false);
  useLeaveGuard(saving, 'dutyPlan');
  const save = async (note: string | undefined): Promise<void> => {
    setSaving(true);
    try {
      await p.onSet(p.date, note);
      setEdit(undefined);
    } finally {
      setSaving(false);
    }
  };
  if (edit !== undefined)
    return (
      <span className={styles.offEdit}>
        <input className={styles.dutyInput} value={edit} placeholder="예: 개교기념일" autoFocus disabled={saving} onChange={(e) => setEdit(e.target.value)} />
        <button type="button" className={styles.dutyBtn} disabled={saving} onClick={() => save(edit.trim() || '당번 없음')}>
          {saving ? '저장 중' : '없음으로'}
        </button>
        <button type="button" className={styles.dutyBtn} disabled={saving} onClick={() => setEdit(undefined)}>
          취소
        </button>
      </span>
    );
  const tag = !p.off ? '' : p.off.kind === 'holiday' ? `🎌 ${p.off.note}` : p.off.kind === 'neis' ? `🏫 ${p.off.note}` : `없음 · ${p.off.note}`;
  const tagClass = p.off && p.off.kind === 'school' ? styles.offSchool : styles.offHoliday;
  return (
    <span className={styles.offEdit}>
      {p.off && (
        <span className={`${styles.roleTag} ${tagClass}`} title={p.off.kind === 'neis' ? 'NEIS 학사일정 휴업일·공휴일' : undefined}>
          {tag}
        </span>
      )}
      {!p.off && p.event && <span className={styles.muted} title="학사일정">🏫 {p.event.name}</span>}
      {p.forcedWork && <span className={styles.muted}>(당번 서는 날로 정함)</span>}
      {p.note && <span className={styles.muted}>{p.note}</span>}
      {!p.off && !p.forcedWork && (
        <button type="button" className={styles.offBtn} disabled={p.busy} onClick={() => setEdit('')} title="개교기념일·재량휴업일처럼 당번이 없는 날로 정합니다(모든 지도)">
          없음
        </button>
      )}
      {p.off && p.off.kind !== 'school' && (
        <button type="button" className={styles.offBtn} disabled={p.busy || saving} onClick={() => save(WORK_DAY)} title="쉬는 날이지만 당번을 서는 날로 정합니다(모든 지도)">
          당번 서기
        </button>
      )}
      {((p.off && p.off.kind === 'school') || p.forcedWork) && (
        <button type="button" className={styles.offBtn} disabled={p.busy || saving} onClick={() => save(undefined)} title="담당자가 정한 것을 지웁니다">
          되돌리기
        </button>
      )}
    </span>
  );
}

/** 옛 목록(was)에서 내가 더하고 뺀 이름만 지금 목록(now)에 얹는다 */
export function mergeNames(mine: string[], was: string[], now: string[]): string[] {
  return now.filter((n) => was.indexOf(n) < 0 || mine.indexOf(n) >= 0).concat(mine.filter((n) => was.indexOf(n) < 0 && now.indexOf(n) < 0));
}

/**
 * 당번 정하기 › 이 지도 선생님: 지도마다 들어가는 선생님이 다르므로 그 지도 당번표 엑셀의 '선생님' 시트를 고친다.
 * 고르기 목록·횟수·순번 채우기·엑셀 양식이 이 명단을 쓴다.
 */
export function KindTeachersButton(p: {
  kind: IDutyKind;
  pool: { name: string; email: string }[];
  current: { name: string; email: string }[] | undefined;
  /** true = pool(지도 당번 선생님 명단)에 있는 분만 고르기 목록에 보임(뺀 분은 안 보임) */
  poolOnly?: boolean;
  /** 관리 › 지도 당번 선생님에 이 지도 명단이 정해져 있음: 자동 맞추기 때 그 명단으로 돌아간다고 알린다(R7A-1) */
  fixed?: boolean;
  admin?: boolean;
  /** list = 고른 분, before = 창을 열 때(또는 저장한 때) 있던 이름. 엑셀에 실제로 넣은 명단을 돌려준다 */
  onSave: (list: { name: string; email: string }[], before: string[]) => Promise<{ name: string; email: string }[]>;
}): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [picked, setPicked] = React.useState<string[]>([]);
  /** 창을 열 때(또는 저장한 때) 고른 것: 지금 고른 것과 다르면 떠날 때 묻는다 */
  const [was, setWas] = React.useState<string[]>([]);
  /** 그때 시트에 있던 이름 모두(고르기 목록에 안 보이는 분도): 저장할 때 내가 더하고 뺀 분을 가린다 */
  const [before, setBefore] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy ? 'busy' : open && picked.slice().sort().join('|') !== was.slice().sort().join('|') && 'dirty', 'dutyPlan');
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [q, setQ] = React.useState('');
  // 앱 명단 + 지금 시트(명단에 없는 분도 남김)
  const all: { name: string; email: string }[] = [];
  p.pool.concat(p.poolOnly ? [] : p.current || []).forEach((t) => !all.some((x) => x.name === t.name) && all.push(t));
  all.sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  const show = (): void => {
    const now = (p.current && p.current.length ? p.current : p.pool).map((t) => t.name).filter((n) => !p.poolOnly || p.pool.some((t) => t.name === n));
    setPicked(now);
    setWas(now);
    setBefore((p.current && p.current.length ? p.current : p.pool).map((t) => t.name));
    setMsg(undefined);
    setOpen(!open);
  };
  const toggle = (n: string): void => setPicked((x) => (x.indexOf(n) >= 0 ? x.filter((y) => y !== n) : x.concat(n)));
  const backNote = `자동 맞추기가 켜져 있으면 관리에서 정한 명단으로 돌아갑니다. 계속 빼거나 넣으려면 ${p.admin ? '관리 › 지도 당번 선생님에서 바꿔 주세요' : "관리자에게 '관리 › 지도 당번 선생님'에서 바꿔 달라고 해 주세요"}.`;
  const save = async (): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const list = all.filter((t) => picked.indexOf(t.name) >= 0);
      const names = (await p.onSave(list, before)).map((t) => t.name);
      const now = names.filter((n) => !p.poolOnly || p.pool.some((t) => t.name === n));
      // 저장하는 사이 더 고른 것은 남기고, 다른 분이 더하고 뺀 분은 따라간다
      setPicked((x) => mergeNames(x, picked, now));
      setWas(now);
      setBefore(names);
      setMsg({ ok: true, text: `${p.kind.short} 선생님 ${names.length}명을 저장했습니다(${p.kind.short} 당번표 엑셀 '선생님' 시트).${p.fixed ? ` ${backNote}` : ''}` });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };
  const n = p.current ? p.current.length : undefined;
  const shown = all.filter((t) => !q.trim() || t.name.indexOf(q.trim()) >= 0);
  return (
    <>
      <DefaultButton
        text={`👥 ${p.kind.short} 선생님${n !== undefined ? ` ${n}명` : ' (모두)'}`}
        onClick={show}
        title="이 지도에 들어가는 선생님만 고릅니다. 이름 고르기·횟수·순번 채우기·엑셀 양식에 이 명단이 쓰입니다"
      />
      {open && (
        <div className={styles.kindTeachers}>
          <div className={styles.kindTeachersHead}>
            <b>
              {p.kind.icon} {p.kind.name}에 들어가는 선생님 ({picked.length}명)
            </b>
            <input className={styles.dutyInput} placeholder="이름 찾기" value={q} onChange={(e) => setQ(e.target.value)} style={{ width: 120 }} />
            <button type="button" className={styles.pillBtn} onClick={() => setPicked(all.map((t) => t.name))}>
              모두 고르기
            </button>
            <button type="button" className={styles.pillBtn} onClick={() => setPicked([])}>
              모두 빼기
            </button>
          </div>
          {n === undefined && <div className={styles.muted}>아직 이 지도 선생님 명단이 비어 있어 모든 선생님이 들어가 있습니다. 저장하면 {p.kind.short} 당번표 엑셀 &lsquo;선생님&rsquo; 시트에 적힙니다.</div>}
          {p.fixed && <div className={styles.muted}>여기서 바꾼 것은 {backNote}</div>}
          <div className={styles.kindTeachersGrid}>
            {shown.map((t) => (
              <label key={t.name} className={styles.todayPickItem}>
                <input type="checkbox" checked={picked.indexOf(t.name) >= 0} onChange={() => toggle(t.name)} /> {t.name}
              </label>
            ))}
          </div>
          <div style={{ display: 'flex', gap: 8, marginTop: 8, alignItems: 'center', flexWrap: 'wrap' }}>
            <DefaultButton text={busy ? '저장 중...' : '저장'} disabled={busy} onClick={save} primary />
            <DefaultButton text="닫기" disabled={busy} onClick={() => setOpen(false)} />
            {msg && <span className={msg.ok ? styles.okText : styles.badText}>{msg.text}</span>}
          </div>
        </div>
      )}
    </>
  );
}
