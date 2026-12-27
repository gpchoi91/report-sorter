import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { audit } from '../services/audit';
import { friendlyError } from '../services/graph';
import { isoDate } from '../services/dates';
import { safeFileName, saveBlob } from '../services/download';
import { HWPX_TYPE } from '../services/volunteerRegister';
import {
  AttendDoc,
  DOC_NAME,
  IAttend,
  NEIS_PATH,
  SICK_HOWS,
  SICK_PROOFS,
  attendProblems,
  docOf,
  doctorNoteOf,
  firstDayOf,
  lastDayOf,
  newAttendKey,
  putAttendAll,
  seenOf,
  spanText,
  whenText,
  wroteOf
} from '../services/attend';
import { attendFileName, attendPages, fillAttendDocs } from '../services/attendDocs';
import { INeisDay, INeisFile, INeisPaper, matchNeis, neisJoined, neisPapers, neisState, readNeisFiles, reuseKeys } from '../services/attendNeis';
import { ATTEND_NO_FILE, ATTEND_NOT_READ, attendLogOf } from '../services/attendStore';
import type { ISealImage } from '../services/hwpxSeal';
import { DropZone, More } from './AccountShared';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { useLeaveGuard } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';

/** 엑셀에 없어 선생님이 고르는 것(고르지 않으면 양식에 빈칸으로 남는다) */
type Pick1 = Partial<Pick<IAttend, 'reason' | 'proofs' | 'proofText' | 'hows' | 'howText' | 'seen' | 'wrote'>> & {
  on?: boolean;
  /** 고를 때의 구분(엑셀을 다시 받아 구분이 바뀌면 서류와 방법은 다시 고르게) */
  code?: string;
};
/** at: 누른 단추가 있는 칸(그 아래에 보인다) */
type Msg = { type: MessageBarType; text: string; at?: Kind };

type Got = 'retry' | 'none' | 'fixed';
/** 그 날에 남아 있는 고른 것. 엑셀을 다시 받아 구분이 바뀌었으면 고른 때와 신고서가 달라져 켬과 신고서 날짜만 남긴다 */
const live = (c: Pick1 | undefined, d: INeisDay): Pick1 => (!c ? {} : c.code && c.code !== d.code ? { on: c.on, wrote: c.wrote } : c);
export interface INeisState {
  files: INeisFile[];
  books: number;
  failed: { name: string; why: string }[];
  join: boolean;
  /** 고른 것(날마다 들고 있어 묶는 방법을 바꾸거나 엑셀을 더 넣어도 남는다) */
  picks: { [day: string]: Pick1 };
  /**
   * 신고서 파일은 받았는데 출결 기록에 그대로는 없는 날.
   * retry: 다시 하면 기록을 남길 수 있음, none: 반 파일이 없어 남길 수 없음, fixed: '출결 입력'에서 고쳐서 받음(날짜나 종류를 바꿔 기록과 다름)
   */
  /** keys: fixed일 때 고쳐서 남긴 기록(그 기록을 모두 지우면 다시 받지 않은 것이 된다) */
  got: { [day: string]: { g: Got; code: string; keys?: string[] } };
  /** 방금 받은 파일(인쇄하다 놓쳤을 때 다시 받게) */
  last?: { blob: Blob; name: string };
}
const EMPTY: INeisState = { files: [], books: 0, failed: [], join: true, picks: {}, got: {} };
type Kind = AttendDoc | 'none';
const KINDS: Kind[] = ['sick', 'excused', 'none'];
const kindOf = (p: INeisPaper): Kind => docOf(p.list[0].code) || 'none';
/** 양식의 사유 칸에 들어가는 만큼(손으로 넣을 때와 같음) */
const REASON_MAX = 60;
const numOf = (id: string): number => Number(id.slice(-2)) || 0;
const oneLine = (a: IAttend): string => `${whenText(a)} ${spanText(a)} ${a.what}`;
const dayLine = (d: INeisDay): string => `${Number(d.date.slice(5, 7))}월 ${Number(d.date.slice(8, 10))}일 ${numOf(d.id)}번 ${d.student} ${d.code} ${d.what}`;
const toggle = (l: string[], k: string): string[] => (l.indexOf(k) >= 0 ? l.filter((x) => x !== k) : l.concat(k));

function Chips(p: { label: string; all: { key: string }[]; on: string[]; onChange: (l: string[]) => void }): React.ReactElement {
  return (
    <div className={styles.neisPick} role="group" aria-label={p.label}>
      <b>{p.label}</b>
      <div className={styles.pickChips}>
        {p.all.map((x) => {
          const on = p.on.indexOf(x.key) >= 0;
          return (
            <button key={x.key} type="button" className={on ? styles.pickOn : ''} aria-pressed={on} onClick={() => p.onChange(toggle(p.on, x.key))}>
              {x.key}
            </button>
          );
        })}
      </div>
    </div>
  );
}

/** 넣은 엑셀과 고른 것, 거기서 나온 신고서들. 다른 갈래에 다녀와도 남게 부른 화면이 들고 있는다 */
// eslint-disable-next-line @typescript-eslint/explicit-function-return-type
export function useNeis(ctx: IMyClassCtx) {
  const { hr } = ctx;
  const today = isoDate();
  const [v, set] = React.useState<INeisState>(EMPTY);
  const match = React.useMemo(() => matchNeis(v.files, ctx.students, { grade: hr.grade, cls: hr.cls, year: ctx.year }), [v.files, ctx.students, hr.grade, hr.cls, ctx.year]);
  const log = React.useMemo(() => attendLogOf(ctx.detail).list, [ctx.detail]);
  const gotDay = (d: INeisDay): Got | undefined => {
    const g = v.got[d.key];
    if (!g || g.code !== d.code) return undefined;
    const { keys } = g;
    return keys && ctx.detail && !log.some((x) => keys.indexOf(x.key) >= 0) ? undefined : g.g;
  };
  const { papers, have, differ } = React.useMemo(() => {
    const all = match.days.map((d) => ({ d, ...neisState(d, log) }));
    const fresh = all.filter((x) => x.state === 'new').map((x) => x.d);
    // 이미 받은 날과 아직 받지 않은 날은 한 장에 묶지 않는다(받은 날이 다시 들어가거나 새 날이 빠지지 않게)
    const part = (g?: Got): INeisPaper[] => neisPapers(fresh.filter((d) => (gotDay(d) === 'retry' ? undefined : gotDay(d)) === g), v.join);
    const at = (x: INeisPaper): number => fresh.indexOf(x.days[0]);
    return { papers: part().concat(part('fixed'), part('none')).sort((x, y) => at(x) - at(y)), have: all.filter((x) => x.state === 'have'), differ: all.filter((x) => x.state === 'differ') };
  }, [match, log, v.join, v.got]);
  /** 이미 있는 기록과 견주기 전에는 받지 못하게 한다(같은 출결이 두 줄이 되지 않게) */
  const waiting = !ctx.detail && !ctx.detailErr;
  /** 그 신고서에 든 날들에서 고른 것을 모은다: 서류와 방법은 합치고, 글과 날짜는 처음 적은 것 */
  const pickOf = (x: INeisPaper): Pick1 => {
    const l = x.days.map((d) => live(v.picks[d.key], d));
    const first = <K extends keyof Pick1>(k: K): Pick1[K] => (l.filter((c) => c[k] !== undefined)[0] || ({} as Pick1))[k];
    const both = (k: 'proofs' | 'hows'): string[] => l.reduce((all, c) => all.concat((c[k] || []).filter((t) => all.indexOf(t) < 0)), [] as string[]);
    return { on: first('on'), reason: first('reason'), proofs: both('proofs'), proofText: first('proofText'), hows: both('hows'), howText: first('howText'), seen: first('seen'), wrote: first('wrote') };
  };
  const setPick = (l: INeisPaper[], c: Pick1): void => {
    set((s) => {
      const picks = { ...s.picks };
      l.forEach((x) => x.days.forEach((d) => (picks[d.key] = { ...live(picks[d.key], d), ...c, code: d.code })));
      return { ...s, picks };
    });
  };
  const gotOf = (x: INeisPaper): Got | undefined => x.days.map(gotDay).filter((g) => !!g)[0];
  /** 고른 것을 넣은 건들 */
  const listOf = (x: INeisPaper): IAttend[] => {
    const c = pickOf(x);
    const hows = c.hows || [];
    const from = firstDayOf(x.list);
    const to = lastDayOf(x.list);
    return x.list.map((a) => ({
      ...a,
      reason: (c.reason === undefined ? a.reason : c.reason).trim(),
      proofs: c.proofs || [],
      proofText: (c.proofText || '').trim(),
      hows,
      howText: (c.howText || '').trim(),
      seen: hows.length ? c.seen || seenOf(from, to, today) : '',
      wrote: docOf(a.code) ? c.wrote || wroteOf(to, today) : ''
    }));
  };
  const problemOf = (x: INeisPaper): string | undefined => {
    const t = attendProblems(x.list);
    return t && `${whenText(x.list[t.at])} ${x.list[t.at].what}: ${t.text.replace(/^\d+번째 건: /, '')} '자세히 고치기'에서 고칠 수 있습니다.`;
  };
  const isOn = (x: INeisPaper): boolean => {
    const { on } = pickOf(x);
    return !problemOf(x) && (on === undefined ? !gotOf(x) || gotOf(x) === 'retry' : on);
  };
  const dirty = papers.some((x) => {
    const c = pickOf(x);
    const g = gotOf(x);
    return g === 'retry' || (!g && (c.reason !== undefined || !!c.wrote || !!c.proofText || !!(c.proofs || []).length || !!(c.hows || []).length));
  });
  return { v, set, match, log, papers, have, differ, waiting, pickOf, setPick, gotOf, listOf, problemOf, isOn, dirty };
}

/** 우리 반 › 출결 서류·알림 › 나이스 엑셀로 입력: 월별 출결현황 엑셀을 넣으면 학생마다 신고서가 채워지고 출결 기록에 남는다 */
export function AttendNeis(p: {
  ctx: IMyClassCtx;
  neis: ReturnType<typeof useNeis>;
  saveLog: (fn: (l: IAttend[]) => IAttend[]) => Promise<void>;
  teacher: string;
  stamp?: ISealImage;
  sealBox: React.ReactElement;
  onLog: () => void;
  /** '출결 입력'에 열어 고치는 중인 날들. 그 신고서는 여기서 받지 않는다(고친 것이 빠지거나 두 줄이 되지 않게) */
  editing: string[];
  /** 한 벌을 '출결 입력' 화면에서 고치기(days = 그 신고서의 날들). 이미 열려 있으면 그 화면으로 돌아가기만 한다 */
  onOpen: (l: IAttend[], days: string[], own: { wrote: boolean; seen: boolean }) => Promise<void>;
  /** 고치던 것을 버리고 여기서 받기 */
  onClose: () => void;
}): React.ReactElement {
  const { ctx } = p;
  const { hr } = ctx;
  const { v, set, match, log, papers, have, differ, waiting, pickOf, setPick, gotOf, listOf, problemOf, isOn, dirty } = p.neis;
  const today = isoDate();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<Msg | undefined>();
  const [ask, askEl] = useConfirm();
  const patch = (x: Partial<INeisState>): void => set((s) => ({ ...s, ...x }));

  useLeaveGuard(busy ? 'busy' : undefined, 'attendNeisBusy');

  // 받은 카드가 사라져 화면이 짧아져도 결과가 보이게 안내로 옮겨 간다
  const barRef = React.useRef<HTMLDivElement>(null);
  React.useEffect(() => {
    const el = barRef.current;
    if (!msg || !el) return;
    if (el.scrollIntoView) el.scrollIntoView({ block: 'center' });
    el.focus({ preventScroll: true });
  }, [msg]);

  const put = async (fs: File[]): Promise<void> => {
    setBusy('엑셀을 읽는 중...');
    setMsg(undefined);
    try {
      // 나이스에서 나중에 받은 엑셀이 이기게 파일 시각 순서로 읽는다
      const list = fs.slice().sort((a, b) => (a.lastModified || 0) - (b.lastModified || 0));
      const got = await readNeisFiles(await Promise.all(list.map(async (f) => ({ name: f.name, data: await f.arrayBuffer() }))));
      set((s) => ({ ...s, files: s.files.concat(got.files.map((f) => ({ ...f, book: s.books + (f.book || 0) }))), books: s.books + got.books, failed: got.failed }));
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `엑셀을 읽지 못했습니다. ${friendlyError(e)}` });
    }
    setBusy(undefined);
  };
  const clear = async (): Promise<void> => {
    if (dirty && !(await ask('엑셀에서 읽은 것과 고른 것을 비웁니다. 이미 받은 서류와 출결 기록은 그대로입니다.', '비우기', { safe: true }))) return;
    set({ ...EMPTY, join: v.join });
    setMsg(undefined);
  };

  const sum = (l: INeisPaper[]): number => l.reduce((n, x) => n + attendPages(listOf(x)).length, 0);
  /** 고른 신고서를 한 파일로 받고 기록을 남긴다(신고서가 없는 구분은 기록만) */
  const go = async (kind: Kind, l: INeisPaper[]): Promise<void> => {
    setBusy(kind === 'none' ? '기록하는 중...' : '서류를 만드는 중...');
    setMsg(undefined);
    // 한꺼번에 만들어도 기록번호가 겹치지 않게 때를 1밀리초씩 달리한다
    const t0 = Date.now();
    let n = 0;
    const sets = l.map((x) => {
      const list = listOf(x).map((a) => ({ ...a, key: newAttendKey(new Date(t0 + n++)), at: today }));
      return { days: x.days, list: list.length > 1 ? list.map((a) => ({ ...a, group: list[0].key })) : list };
    });
    const done: string[] = [];
    let last = v.last;
    try {
      if (kind !== 'none') {
        const docs = sets.map((s) => ({ list: s.list, info: { grade: hr.grade, cls: hr.cls, num: numOf(s.list[0].id), teacher: p.teacher, seal: p.stamp } }));
        const data = await fillAttendDocs(docs);
        const months = sets
          .map((s) => Number(s.list[0].from.slice(5, 7)))
          .filter((m, i, all) => all.indexOf(m) === i)
          // 학년도 순서(3월~다음 해 2월)
          .sort((a, b) => ((a + 9) % 12) - ((b + 9) % 12));
        const name = safeFileName(docs.length === 1 ? attendFileName(docs[0].list, docs[0].info) : `${DOC_NAME[kind]} ${hr.grade}-${hr.cls} ${months.map((m) => `${m}월`).join('·')} ${sum(l)}장.hwpx`);
        last = { blob: new Blob([data], { type: HWPX_TYPE }), name };
        const hint = saveBlob(last.blob, name, { note: false });
        audit('myclass', '출결 서류 받기', docs.length, `${hr.grade}-${hr.cls}`);
        done.push(`'${name}' 파일 내려받기를 시작했습니다.${hint ? ` ${hint}` : ''}`);
      }
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `서류를 만들지 못했습니다. ${friendlyError(e)}`, at: kind });
      setBusy(undefined);
      return;
    }
    const got: INeisState['got'] = {};
    let warn = false;
    try {
      setBusy('기록을 저장하는 중...');
      await p.saveLog((old) => sets.reduce((all, s) => putAttendAll(all, reuseKeys(old, s.list)), old));
      done.push(kind === 'none' ? '출결 기록에 남겼습니다.' : "출결 기록에도 남겼습니다. 고치거나 한 명씩 다시 받으려면 '출결 기록'으로 가세요.");
    } catch (e) {
      const t = friendlyError(e);
      warn = true;
      const none = t === ATTEND_NO_FILE;
      if (kind !== 'none') sets.forEach((s) => s.days.forEach((d) => (got[d.key] = { g: none ? 'none' : 'retry', code: d.code })));
      done.push(none ? t : `기록은 저장하지 못했습니다. ${t === ATTEND_NOT_READ ? '우리 반 학생 정보 파일을 아직 읽지 못했습니다.' : t} 잠시 뒤 다시 누르면 기록도 다시 저장합니다.`);
    }
    set((s) => {
      const picks = { ...s.picks };
      sets.forEach((q) => q.days.forEach((d) => (picks[d.key] = { ...picks[d.key], on: undefined })));
      const rest = { ...s.got };
      sets.forEach((q) => q.days.forEach((d) => delete rest[d.key]));
      return { ...s, picks, got: { ...rest, ...got }, last };
    });
    setBusy(undefined);
    setMsg({ type: warn ? MessageBarType.warning : MessageBarType.success, text: done.join(' '), at: kind });
  };
  const bar = (at?: Kind): React.ReactElement | null =>
    msg && msg.at === at ? (
      <div key={at || 'top'} ref={barRef} tabIndex={-1} style={{ outline: 'none' }}>
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      </div>
    ) : null;
  const section = (kind: Kind): React.ReactElement | null => {
    const l = papers.filter((x) => kindOf(x) === kind);
    const isOpen = (x: INeisPaper): boolean => x.days.some((d) => p.editing.indexOf(d.key) >= 0);
    if (!l.length) return bar(kind);
    const on = l.filter((x) => isOn(x) && !isOpen(x));
    const can = l.filter((x) => !problemOf(x) && !isOpen(x));
    const name = kind === 'none' ? '신고서가 없는 출결' : DOC_NAME[kind];
    const pages = kind === 'none' ? 0 : sum(on);
    /** 한꺼번에 고르기에서 모두 같은 값일 때만 켜진 것으로 보인다 */
    const same = (k: 'proofs' | 'hows'): string[] => (can.length ? (pickOf(can[0])[k] || []).filter((t) => can.every((x) => (pickOf(x)[k] || []).indexOf(t) >= 0)) : []);
    const allSame = (k: 'proofs' | 'hows', next: string[]): void => {
      const was = same(k);
      const add = next.filter((t) => was.indexOf(t) < 0);
      const cut = was.filter((t) => next.indexOf(t) < 0);
      set((s) => {
        const picks = { ...s.picks };
        can.forEach((x) => {
          const now = (pickOf(x)[k] || []).filter((t) => cut.indexOf(t) < 0 && add.indexOf(t) < 0).concat(add);
          x.days.forEach((d) => (picks[d.key] = { ...live(picks[d.key], d), [k]: now, code: d.code }));
        });
        return { ...s, picks };
      });
    };
    return (
      <div className={styles.section} key={kind}>
        <div className={styles.attTop}>
          <div className={styles.sectionTitle} style={{ margin: 0 }}>
            {name} <span className={styles.muted}>{kind === 'none' ? `${l.length}건` : `${sum(l)}장`}</span>
          </div>
          {can.length > 1 && (
            <button type="button" className={styles.linkBtn} onClick={() => setPick(can, { on: on.length < can.length })}>
              {on.length < can.length ? '모두 고르기' : '모두 빼기'}
            </button>
          )}
        </div>
        {kind === 'none' && <p className={styles.attHint} style={{ margin: '0 0 10px' }}>미인정과 기타는 학교 신고서 서식이 없습니다. 출결 기록에는 남길 수 있습니다.</p>}
        {kind !== 'none' && can.length > 1 && (
          <div className={styles.neisAll}>
            <span className={styles.muted}>한꺼번에 고르기(아래에서 학생마다 바꿀 수 있습니다)</span>
            {kind === 'sick' && <Chips label="확인 방법" all={SICK_HOWS.filter((h) => h.key !== '기타')} on={same('hows')} onChange={(x) => allSame('hows', x)} />}
            <label className={styles.neisPick}>
              <b>신고서 날짜</b>
              <input
                type="date"
                aria-label={`${name} 날짜 모두`}
                value={can.every((x) => listOf(x)[0].wrote === listOf(can[0])[0].wrote) ? listOf(can[0])[0].wrote : ''}
                onChange={(e) => e.target.value && setPick(can, { wrote: e.target.value })}
              />
            </label>
          </div>
        )}
        {l.map((x) => {
          const c = pickOf(x);
          const list = listOf(x);
          const g = gotOf(x);
          const joined = neisJoined(x, log);
          const opened = isOpen(x);
          const bad = opened ? undefined : problemOf(x);
          const note = doctorNoteOf(list);
          const a = list[0];
          const guess = x.guess.filter((k) => k !== '사유' || c.reason === undefined);
          const who = `${numOf(a.id)}번 ${a.name}`;
          return (
            <div key={x.id} className={`${styles.neisCard} ${isOn(x) && !opened ? styles.neisOn : ''}`} role="group" aria-label={`${who} ${name}`}>
              <div className={styles.neisHead}>
                <label className={styles.volCheck}>
                  <input type="checkbox" checked={isOn(x) && !opened} disabled={!!bad || opened} onChange={(e) => setPick([x], { on: e.target.checked })} />
                  <b>{who}</b>
                </label>
                <span className={styles.neisWhen}>
                  {kind === 'none' && `${a.code} `}
                  {list.map(oneLine).join(', ')}
                </span>
                {g && !opened && <span className={g === 'retry' ? styles.volTagWarn : styles.volTagOk}>{g === 'none' ? '받음(기록 없음)' : g === 'fixed' ? '고쳐서 받음' : '받음, 기록은 아직'}</span>}
                <button type="button" className={styles.linkBtn} onClick={() => p.onOpen(list, x.days.map((d) => d.key), { wrote: !!c.wrote, seen: !!c.seen })}>
                  {opened ? '이어서 고치기' : '자세히 고치기'}
                </button>
              </div>
              {opened && (
                <p className={styles.neisWarn}>
                  &apos;출결 입력&apos;에서 고치는 중입니다. 거기서 받아 주세요.{' '}
                  <button type="button" className={styles.linkBtn} onClick={p.onClose}>
                    고치던 것 버리고 여기서 받기
                  </button>
                </p>
              )}
              {bad && <p className={styles.badText}>{bad}</p>}
              {guess.length > 0 && <p className={styles.neisWarn}>엑셀의 {guess.join('와 ')} 칸이 비어 있는 날이 있어 바로 앞 줄과 같게 넣었습니다. 확인해 주세요.</p>}
              {joined && (
                <p className={styles.neisWarn}>
                  바로 이어지는 결석({oneLine(joined)})이 이미 출결 기록에 있습니다. 한 신고서로 내려면 &apos;출결 기록&apos;에서 그 기록의 날짜를 늘려 주세요.
                </p>
              )}
              {!opened && (
              <div className={styles.neisBody}>
                <label className={`${styles.neisPick} ${styles.neisWide}`}>
                  <b>사유</b>
                  <input type="text" maxLength={REASON_MAX} value={c.reason === undefined ? a.reason : c.reason} placeholder="엑셀에 사유가 없습니다" onChange={(e) => setPick([x], { reason: e.target.value })} />
                  {a.reason.length > REASON_MAX && <small className={styles.neisWarn}>사유가 {REASON_MAX}자를 넘어 신고서가 다음 쪽으로 넘칠 수 있습니다. 줄여 주세요.</small>}
                </label>
                {kind === 'sick' && (
                  <>
                    <Chips label="첨부 서류" all={SICK_PROOFS} on={c.proofs || []} onChange={(q) => setPick([x], { proofs: q })} />
                    {(c.proofs || []).indexOf('기타') >= 0 && (
                      <label className={styles.neisPick}>
                        <b>기타 서류</b>
                        <input type="text" maxLength={12} value={c.proofText || ''} onChange={(e) => setPick([x], { proofText: e.target.value })} />
                      </label>
                    )}
                    <Chips label="확인 방법" all={SICK_HOWS} on={c.hows || []} onChange={(q) => setPick([x], { hows: q })} />
                    {(c.hows || []).indexOf('기타') >= 0 && (
                      <label className={styles.neisPick}>
                        <b>기타 방법</b>
                        <input type="text" maxLength={16} value={c.howText || ''} onChange={(e) => setPick([x], { howText: e.target.value })} />
                      </label>
                    )}
                  </>
                )}
                {kind === 'excused' && (
                  <label className={`${styles.neisPick} ${styles.neisWide}`}>
                    <b>증빙 서류</b>
                    <input type="text" maxLength={60} value={c.proofText || ''} placeholder="예: 진료확인서" onChange={(e) => setPick([x], { proofText: e.target.value })} />
                  </label>
                )}
                {a.hows.length > 0 && (
                  <label className={styles.neisPick}>
                    <b>확인한 날</b>
                    <input type="date" value={a.seen} onChange={(e) => e.target.value && setPick([x], { seen: e.target.value })} />
                  </label>
                )}
                {kind !== 'none' && (
                  <label className={styles.neisPick}>
                    <b>신고서 날짜</b>
                    <input type="date" value={a.wrote} onChange={(e) => e.target.value && setPick([x], { wrote: e.target.value })} />
                  </label>
                )}
              </div>
              )}
              {g === 'fixed' && !opened && <p className={styles.attHint}>&apos;출결 입력&apos;에서 날짜나 종류를 고쳐 이미 받았습니다. 거기서 뺀 날이면 다시 골라 주세요.</p>}
              {note && !opened && note.level === 'need' && <div className={styles.attNeed}>⚠️ {note.text}</div>}
            </div>
          );
        })}
        {bar(kind)}
        <div className={styles.attGo}>
          <span className={styles.muted}>
            {kind === 'none' ? '' : pages ? '한 파일로 받아지고, 출결 기록에도 남습니다.' : '받을 학생을 골라 주세요.'}
          </span>
          <button type="button" className={styles.volGo} disabled={!on.length || waiting} onClick={() => go(kind, on)}>
            {kind === 'none' ? `📋 출결 기록에 ${on.length}건 남기기` : `📄 ${name} ${pages}장 받기`}
          </button>
        </div>
      </div>
    );
  };

  const bad = match.bad;
  return (
    <fieldset disabled={!!busy} className={styles.attForm} aria-busy={!!busy || undefined}>
      {askEl}
      <div className={styles.section}>
        <div className={styles.sectionTitle}>나이스 월별 출결현황 엑셀 넣기</div>
        <p className={styles.neisPath}>
          나이스에서 이 순서로 눌러 받으세요.
          <br />
          {NEIS_PATH.map((x, i) => (
            <React.Fragment key={x}>
              {i > 0 && ' › '}
              <b>{x}</b>
            </React.Fragment>
          ))}
        </p>
        <DropZone
          icon="📥"
          title="받은 엑셀을 여기에 놓거나 눌러서 고르세요"
          hint="압축하지 않고 그대로 넣습니다. 여러 달이면 여러 개를 한 번에 넣어도 됩니다."
          label="나이스 출결 엑셀 넣기"
          accept=".xlsx,.xls,.zip"
          disabled={!!busy}
          onFiles={put}
        />
        {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
        {bar()}
        {v.failed.map((f, i) => (
          <p key={i} className={styles.badText}>
            &apos;{f.name}&apos;: {f.why}
          </p>
        ))}
        {v.files.length > 0 && (
          <div className={styles.attTop} style={{ margin: '10px 0 0' }}>
            <span>
              엑셀 {v.books}개에서 우리 반 출결 <b>{match.days.length}건</b>을 읽었습니다.
              {match.same > 0 && <span className={styles.muted}> 여러 파일에 똑같이 있는 {match.same}건은 한 번만 넣었습니다.</span>}
            </span>
            <button type="button" className={styles.linkBtn} onClick={clear}>
              비우고 다시 넣기
            </button>
          </div>
        )}
      </div>
      {v.files.length > 0 && !ctx.detail && !ctx.detailErr && <Spinner size={SpinnerSize.small} label="이미 있는 출결 기록과 맞춰 보는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {bad.length > 0 && (
        <div className={styles.attNeed} style={{ margin: '0 0 12px' }}>
          넣지 못했거나 확인할 것이 {bad.length}건 있습니다.
          <ul style={{ margin: '4px 0 0', paddingLeft: 18, fontWeight: 400 }}>
            {bad.map((t, i) => (
              <li key={i}>{t}</li>
            ))}
          </ul>
        </div>
      )}
      {differ.length > 0 && (
        <div className={styles.attNeed} style={{ margin: '0 0 12px' }}>
          출결 기록과 나이스가 다른 것이 {differ.length}건 있어 넣지 않았습니다. 나이스가 맞으면 &apos;출결 기록&apos;에서 고쳐 주세요.
          <ul style={{ margin: '4px 0 0', paddingLeft: 18, fontWeight: 400 }}>
            {differ.map((x) => (
              <li key={x.d.key}>
                {dayLine(x.d)}
                {x.rec && ` (기록에는 ${x.rec.code} ${oneLine(x.rec)})`}
              </li>
            ))}
          </ul>
        </div>
      )}
      {papers.some((x) => kindOf(x) !== 'none') && (
        <>
          <div className={styles.attTop}>
            <Segment
              items={[
                { key: 'join', text: '같은 달 같은 사유는 한 장에' },
                { key: 'each', text: '한 번 빠질 때마다 한 장' }
              ]}
              value={v.join ? 'join' : 'each'}
              onChange={(k) => patch({ join: k === 'join' })}
            />
          </div>
          <p className={styles.attHint} style={{ margin: '0 0 12px' }}>
            누가, 언제, 어떻게 빠졌는지는 엑셀에서 채웠습니다. 첨부 서류와 확인 방법은 엑셀에 없으니 골라 주세요. 고르지 않으면 신고서에 빈칸으로 둡니다.
          </p>
        </>
      )}
      {papers.some((x) => kindOf(x) !== 'none') && p.sealBox}
      {KINDS.map(section)}
      {v.files.length > 0 && !papers.length && !have.length && !differ.length && !match.days.length && <p className={styles.muted}>엑셀에서 넣을 출결을 찾지 못했습니다.</p>}
      {(have.length > 0 || v.last) && v.files.length > 0 && (
        <div className={styles.section}>
          {have.length > 0 && <More title={`이미 출결 기록에 있는 ${have.length}건은 위에 다시 넣지 않았습니다`} items={have.map((x) => dayLine(x.d))} />}
          <div className={styles.attBlank}>
            {have.length > 0 && (
              <button type="button" className={styles.folderBtn} onClick={p.onLog}>
                📋 출결 기록에서 학생별로 보기
              </button>
            )}
            {v.last && (
              <button type="button" className={styles.linkBtn} onClick={() => v.last && saveBlob(v.last.blob, v.last.name, { note: false })}>
                방금 받은 파일 다시 받기
              </button>
            )}
          </div>
        </div>
      )}
    </fieldset>
  );
}

