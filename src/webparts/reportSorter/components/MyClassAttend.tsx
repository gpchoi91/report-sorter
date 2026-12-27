import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { fitEnd, isoDate } from '../services/dates';
import { addDays } from '../services/duty';
import { safeFileName, saveBlob, XLSX_TYPE } from '../services/download';
import {
  ATTEND_CODES,
  ATTEND_WHATS,
  AttendCode,
  AttendWhat,
  DOC_NAME,
  EXCUSED_REASONS,
  IAttend,
  SICK_HOWS,
  SICK_PROOFS,
  attendExport,
  attendByStudent,
  attendMonths,
  attendProblems,
  docOf,
  doctorNoteOf,
  edgeName,
  firstDayOf,
  groupOf,
  lastDayOf,
  missedPeriods,
  newAttendKey,
  proofState,
  putAttendAll,
  schoolDays,
  seenOf,
  spanText,
  whenText,
  wroteOf
} from '../services/attend';
import { BLANK_FORMS, BlankForm, attendFileName, blankForm, fillAttendDoc } from '../services/attendDocs';
import { ATTEND_NO_FILE, ATTEND_NOT_READ, attendLogOf, saveAttendLog } from '../services/attendStore';
import { HWPX_TYPE } from '../services/volunteerRegister';
import { mySealFor } from '../services/sealStore';
import { shortName } from '../services/classify';
import { textWorkbook } from '../services/myClassStore';
import { AttendPreview } from './AttendPreview';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { MyClassNotify } from './MyClassNotify';
import { INeisDay, neisState, reuseKeys } from '../services/attendNeis';
import { AttendNeis, useNeis } from './AttendNeis';
import { SealBox, useSeal } from './Seal';
import { useLeaveGuard } from './useLeaveGuard';
import type { IMyClassCtx } from './MyClassView';

type View = 'form' | 'neis' | 'log' | 'notify';
/** 건마다 다른 값(나머지는 한 서류에 함께 쓰는 값) */
const SPAN: (keyof IAttend)[] = ['what', 'from', 'to', 'days', 'p', 'periods'];
/** 손으로 고친 날짜. 'old'는 전에 적은 기록에 있던 신고서 날짜(마지막 날이 그 뒤로 늘면 다시 맞춘다) */
type Own = { wrote?: boolean | 'old'; seen?: boolean };
type Msg = { type: MessageBarType; text: string };
/** was: 학생을 바꿔 받았는데 저장하지 못했을 때, 그 앞 학생의 남긴 기록(그 학생으로 되돌아오면 이어 쓴다) */
type Base = {
  list: IAttend[];
  saved: boolean;
  edit?: boolean;
  was?: Base;
  /** 나이스 엑셀에서 온 기록이면 그 학생과 날들(이어서 또 고쳐도 엑셀 화면이 알게) */
  neis?: { id: string; days: string[] };
};

/** 알리기 화면에는 다시 누를 단추가 없어 ATTEND_NOT_READ의 앞 문장만 쓴다 */
const NOT_READ = '우리 반 학생 정보 파일을 아직 읽지 못했습니다.';

const VIEWS: { key: View; text: string }[] = [
  { key: 'form', text: '✏️ 출결 입력' },
  { key: 'neis', text: '📥 나이스 엑셀로 입력' },
  { key: 'log', text: '📋 출결 기록' },
  { key: 'notify', text: '📣 알림만 보내기' }
];

const blank = (today: string): IAttend => ({
  key: '',
  id: '',
  name: '',
  code: '질병',
  what: '결석',
  from: today,
  to: today,
  days: schoolDays(today, today).length,
  p: 1,
  periods: [],
  reason: '',
  proofs: [],
  proofText: '',
  hows: [],
  howText: '',
  seen: '',
  wrote: '',
  got: false,
  told: 0,
  at: ''
});

/** 이 날 다음의 첫 수업일(한 건 더 넣을 때의 날짜) */
const nextDay = (d: string): string => schoolDays(addDays(d, 1), addDays(d, 14))[0] || addDays(d, 1);
const oneLine = (a: IAttend): string => `${whenText(a)} ${a.what === '결과' && !a.periods.length ? '교시를 골라 주세요' : spanText(a)} ${a.what}`;

const toggle = (l: string[], k: string): string[] => (l.indexOf(k) >= 0 ? l.filter((x) => x !== k) : l.concat(k));

function Checks(p: { all: { key: string }[]; on: string[]; onChange: (l: string[]) => void }): React.ReactElement {
  return (
    <div className={styles.attChecks}>
      {p.all.map((x) => (
        <label key={x.key} className={styles.volCheck}>
          <input type="checkbox" checked={p.on.indexOf(x.key) >= 0} onChange={() => p.onChange(toggle(p.on, x.key))} />
          {x.key}
        </label>
      ))}
    </div>
  );
}

/** 우리 반 › 출결 서류·알림: 한 번 넣으면 학교 양식이 채워지고, 그 시간 수업 선생님께 알릴 준비가 된다 */
export function MyClassAttend({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { hr, graph } = ctx;
  const today = isoDate();
  const [view, setView] = React.useState<View>('form');
  /** 한 서류에 넣을 건들(보통 한 건). 학생·구분·사유·서류는 모든 건이 같고, 종류와 날짜만 다르다 */
  const [l, setL] = React.useState<IAttend[]>(() => [blank(today)]);
  const [at, setAt] = React.useState(0);
  const a = l[at] || l[0];
  /** 신고서 날짜·확인한 날을 손으로 고쳤으면 날짜를 바꿔도 덮지 않는다 */
  const [own, setOwn] = React.useState<Own>({});
  const [dirty, setDirty] = React.useState(false);
  /** 마지막으로 받은 것(또는 기록에서 '고치기'로 연 것). 이어 고치면 그 기록을 고치지만, 학생을 바꾸면 새 기록으로 넣는다 */
  const [base, setBase] = React.useState<Base | undefined>();
  const other = !!base && (a.id !== base.list[0].id || a.name !== base.list[0].name);
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<Msg | undefined>();
  /** 알리는 중인 기록들(있으면 '이 선생님들께 알릴까요?' 화면) */
  const [tell, setTell] = React.useState<IAttend[] | undefined>();
  /** 이번 알리기 화면에서 보낸 분(기록번호 → 계정). 다시 보내거나 더 보내도 한 분은 한 번만 센다 */
  const toldNow = React.useRef<{ [key: string]: string[] }>({});
  /** 알리는 중인 기록을 앞에서 저장하지 못했는지(알림을 보낼 때 함께 저장하고, 그래도 안 되면 입력을 지우지 않는다) */
  const unsaved = React.useRef(false);
  /** 보낸 뒤 저장하는 중(마치기는 이것이 끝난 뒤에) */
  const saving = React.useRef<Promise<void> | undefined>();
  const openTell = (x: IAttend[], notSaved: boolean = false): void => {
    toldNow.current = {};
    unsaved.current = notSaved;
    saving.current = undefined;
    setTell(x);
  };
  const neis = useNeis(ctx);
  /** 엑셀 화면의 '자세히 고치기'로 열어 아직 기록에 남기지 않은 신고서(그 학생과 날들) */
  const [opened, setOpened] = React.useState<{ id: string; days: string[] } | undefined>();
  /** 엑셀 화면에서 넘어오면 출결 기록을 학생별·전체로 연다 */
  const [logBy, setLogBy] = React.useState<'date' | 'student'>('date');
  const seal = useSeal(graph);
  const teacher = shortName(hr.teacherName || ctx.myName);
  const stamp = mySealFor(seal.seal, ctx.myName, teacher);
  const place = '담임';
  const editing = opened && opened.id === a.id ? opened.days : [];
  const maxP = ctx.sched && ctx.sched.cls ? ctx.sched.cls.periods : 7;
  const doc = docOf(a.code);
  const st = ctx.students.filter((s) => s.id === a.id && s.name === a.name)[0];
  const numOf = (x: IAttend): number => Number(x.id.slice(-2)) || 0;
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty', 'attend');
  // 적던 서류는 이 화면이 들고 있어 갈래를 오가도 남는다. 알리는 중·기록을 고치는 중이면 결과를 볼 수 있게 기다린다
  useLeaveGuard(neis.dirty && 'dirty', 'attendNeis');
  const [stay, stayEl] = useStay(['attend', 'attendNeis']);
  React.useEffect(() => {
    ctx.needTeachers();
  }, []);

  /** 모든 건의 날짜로 신고서 날짜와 확인한 날을 정해 넣는다 */
  const fill = (list: IAttend[], o: Own): void => {
    const from = firstDayOf(list);
    const to = lastDayOf(list);
    const v: Partial<IAttend> = {};
    if (!o.wrote || (o.wrote === 'old' && list[0].wrote < to)) v.wrote = wroteOf(to, today);
    if (!o.seen) v.seen = list[0].hows.length ? seenOf(from, to, today) : '';
    setOwn(o);
    setL(list.map((x) => ({ ...x, ...v })));
    setDirty(true);
    setMsg(undefined);
  };
  /** 고친 값 넣기: 종류와 날짜는 보고 있는 건에만, 나머지는 모든 건에. 날짜가 바뀌면 딸린 값(끝 날·날수·신고서 날짜)도 맞춘다 */
  const set = (v: Partial<IAttend>, mine: Own = {}): void => {
    const both: Partial<IAttend> = {};
    (Object.keys(v) as (keyof IAttend)[]).filter((k) => SPAN.indexOf(k) < 0).forEach((k) => ((both as { [k: string]: unknown })[k] = v[k]));
    if (v.code !== undefined && v.code !== a.code) {
      both.proofText = '';
      both.proofs = [];
    }
    const n = { ...a, ...v };
    // 마지막 날을 키보드로 치는 중에는 그대로 두고, 칸을 떠날 때 첫날보다 앞이면 맞춘다(계산은 늘 fit)
    n.to = n.what !== '결석' ? n.from : v.to !== undefined ? v.to : fitEnd(n.from, n.to);
    if (v.from !== undefined || v.to !== undefined || v.what !== undefined) n.days = n.what === '결석' ? schoolDays(n.from, n.to).length : 1;
    if (v.what === '조퇴' && a.what !== '조퇴') n.p = Math.min(5, maxP);
    if (v.what === '지각' && a.what !== '지각') n.p = 1;
    // 다른 학생으로 바꿔 받다가 저장하지 못한 뒤 앞 학생으로 되돌아오면 앞 학생의 기록을 이어 고친다(두 줄이 되지 않게)
    const was = base && base.was;
    const back = was && v.id === was.list[0].id && v.name === was.list[0].name ? was : undefined;
    if (back) setBase(back);
    const marks = (i: number): Partial<IAttend> => {
      if (!back) return {};
      const b = back.list[i];
      return { key: b ? b.key : '', at: b ? b.at : '', got: !!b && b.got, told: b ? b.told : 0, group: back.list[0].group };
    };
    fill(l.map((x, i) => ({ ...(i === at ? n : x), ...both, ...marks(i) })), { ...own, ...mine });
  };
  /** 한 건 더: 지각 다음은 같은 날 조퇴, 나머지는 다음 수업일에 같은 종류로 시작한다(고칠 수 있음) */
  const addOne = (): void => {
    const late = a.what === '지각' && !l.some((x) => x.what === '조퇴' && x.from === a.from);
    const from = late ? a.from : nextDay(l.reduce((d, x) => (x.to > d ? x.to : d), a.to));
    // 안내·받음 표시는 새로 더한 건에 이어 쓰지 않는다(R3E-1: 받은 적 없는 날이 '다 받음'이 되지 않게)
    const n: IAttend = { ...a, key: '', at: '', told: 0, got: false, from, to: from, days: 1, periods: [], what: late ? '조퇴' : a.what, p: late ? Math.min(5, maxP) : a.p };
    fill(l.concat(n), own);
    setAt(l.length);
  };
  const dropOne = (i: number): void => {
    fill(l.filter((_, n) => n !== i), own);
    setAt(at > i || at === l.length - 1 ? Math.max(0, at - 1) : at);
  };
  const reset = (): void => {
    setOpened(undefined);
    setL([blank(today)]);
    setAt(0);
    setOwn({});
    setBase(undefined);
    setDirty(false);
  };
  /** 적던 내용을 지워도 되는지(계속 적겠다고 하면 입력 화면으로) */
  const canDrop = async (): Promise<boolean> => {
    if (!dirty || (await ask('출결 입력에 적던 내용이 있습니다. 지우고 계속할까요?', '지우고 계속', { cancelText: '계속 적기', safe: true }))) return true;
    setView('form');
    return false;
  };
  const startNew = async (): Promise<void> => {
    if (!(await canDrop())) return;
    reset();
    setMsg(undefined);
    setView('form');
  };
  const fit = l.map((x) => ({ ...x, to: fitEnd(x.from, x.to) }));
  const problem = attendProblems(fit);
  const note = doctorNoteOf(l);

  const saveLog = (fn: (l: IAttend[]) => IAttend[]): Promise<void> =>
    saveAttendLog(
      {
        graph,
        loc: ctx.data.settingsLoc,
        year: ctx.year,
        grade: hr.grade,
        cls: hr.cls,
        detail: ctx.detail,
        save: (latest) => ctx.saveStudents(latest.students, latest.counsels, latest, true)
      },
      fn
    );
  const getDoc = async (x: IAttend[]): Promise<string> => {
    const info = { grade: hr.grade, cls: hr.cls, num: numOf(x[0]), teacher, seal: stamp };
    const data = await fillAttendDoc(x, info);
    const file = safeFileName(attendFileName(x, info));
    const hint = saveBlob(new Blob([data], { type: HWPX_TYPE }), file, { note: false });
    audit('myclass', '출결 서류 받기', 1, `${hr.grade}-${hr.cls}`);
    return `'${file}' 파일 내려받기를 시작했습니다.${hint ? ` ${hint}` : ''}`;
  };

  /** 엑셀에서 가져온 것을 다 고쳤음을 엑셀 화면에 알린다. 다른 학생으로 바꿔 받았거나 기록이 엑셀과 같으면 표시할 것이 없다 */
  const close = (g: 'fixed' | 'none', x: IAttend[], fresh: boolean = false): void => {
    const src = opened || (!fresh && base && base.neis);
    if (!src) return;
    // 미인정과 기타는 받은 서류가 없어 '받음'으로 두지 않는다
    if (src.id === x[0].id && (g === 'fixed' || docOf(x[0].code))) {
      const days = neis.match.days.filter((d) => src.days.indexOf(d.key) >= 0);
      const same = (d: INeisDay): boolean => neisState(d, x).state === 'have';
      // 엑셀에 없던 날로 옮겼을 때만 고친 것이다. 빼기만 한 날은 아직 받지 않은 것이라 엑셀 화면에 그대로 남긴다
      const on = days.filter(same).map((d) => d.date);
      const news = x.filter((q) => (q.what === '결석' ? schoolDays(q.from, q.to) : [q.from]).some((t) => on.indexOf(t) < 0)).map((q) => q.key);
      const moved = news.length > 0;
      neis.set((s) => {
        const got = { ...s.got };
        const picks = { ...s.picks };
        days.forEach((d) => {
          delete got[d.key];
          if (g === 'none' ? moved || same(d) : moved && !same(d)) got[d.key] = { g, code: d.code, keys: g === 'fixed' ? news : undefined };
          picks[d.key] = { ...picks[d.key], on: undefined };
        });
        return { ...s, got, picks };
      });
    }
    setOpened(undefined);
  };

  /** 서류를 받고 기록을 남긴다. next면 이어서 선생님께 알리기 화면으로 */
  const finish = async (next: boolean): Promise<void> => {
    if (problem) {
      setAt(problem.at);
      setMsg({ type: MessageBarType.warning, text: problem.text });
      return;
    }
    // 학생을 바꿨으면 앞 학생 기록은 두고 새 기록으로. 같은 학생이라도 받은 뒤 날짜가 아예 달라졌으면 고치는 것인지 묻는다
    let fresh = other;
    let stop = false;
    if (base && base.saved && !base.edit && !other && !fit.some((q) => base.list.some((b) => q.from <= b.to && b.from <= q.to)))
      fresh = !(await ask(
        `${a.name} 학생은 앞에서 ${base.list.map(oneLine).join(', ')} 기록을 남겼습니다. 지금 날짜는 그 기록과 다릅니다.\n• 다른 날 출결이면 '새 기록으로 남기기'를 눌러 주세요.\n• 앞에서 날짜를 잘못 넣은 것이면 '앞 기록 고치기'를 눌러 주세요.`,
        '앞 기록 고치기',
        { cancelText: '새 기록으로 남기기', safe: true, onDismiss: () => (stop = true) }
      ));
    // 묻는 창을 취소나 Esc로 닫으면 저장도 내려받기도 하지 않는다(R3I-6)
    if (stop) return;
    let x: IAttend[] = fit.map((q) => ({ ...q, ...(fresh ? { key: '', at: '', got: false, told: 0, group: undefined } : {}) })).map((q) => ({ ...q, key: q.key || newAttendKey(), at: q.at || today, reason: q.reason.trim(), proofText: q.proofText.trim(), howText: q.howText.trim() }));
    // 여러 건이면 한 서류로 묶는다. 고치다 한 건만 남아도 묶음을 이어 써야 뺀 건이 기록에서 빠진다
    const group = x.reduce((g, q) => g || q.group || '', '') || (x.length > 1 ? x[0].key : '');
    if (group) x.forEach((q) => (q.group = group));
    setBusy(doc ? '서류를 만드는 중...' : '기록하는 중...');
    setMsg(undefined);
    const done: string[] = [];
    let warn = false;
    /** 다시 하면 남길 수 있는 실패(반 파일이 없는 것은 다시 해도 안 됨) */
    let failed = false;
    try {
      if (doc) done.push(await getDoc(x));
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `서류를 만들지 못했습니다. ${friendlyError(e)}` });
      setBusy(undefined);
      return;
    }
    try {
      setBusy('기록을 저장하는 중...');
      // 엑셀에서 가져온 것은 그사이 엑셀 화면에서 이미 남겼을 수 있어, 같은 건이면 그 기록번호로 고친다
      await saveLog((old) => putAttendAll(old, (x = opened ? reuseKeys(old, x) : x)));
      done.push('출결 기록에 남겼습니다.');
      close('fixed', x, fresh);
    } catch (e) {
      warn = true;
      const t = friendlyError(e);
      failed = t !== ATTEND_NO_FILE;
      if (!failed) close('none', x, fresh);
      if (!failed) done.push(t);
      else if (next) done.push(`기록은 아직 저장하지 못했습니다(알림을 보낼 때 다시 저장합니다). ${t === ATTEND_NOT_READ ? NOT_READ : t}`);
      else done.push(`기록은 저장하지 못했습니다. ${t}`);
    }
    // 같은 내용을 다시 받아도 기록이 두 줄이 되지 않게 기록번호를 이어 쓴다
    setL(x);
    setBase((cur) => (warn && !fresh && cur ? cur : { list: x, saved: !warn, neis: opened || (!fresh && cur ? cur.neis : undefined), was: warn && other && cur ? (cur.saved ? cur : cur.was) : undefined }));
    // 저장하지 못했으면 적은 것이 아직 이 화면에만 있다
    setDirty(failed);
    setBusy(undefined);
    setMsg({ type: warn ? MessageBarType.warning : MessageBarType.success, text: done.join(' ') });
    // 조회나 종례만 빠졌으면 알릴 수업 선생님이 없다
    const some = x.filter((q) => !edgeName(q));
    if (next && some.length) openTell(failed ? x : some, failed);
    else if (next) setMsg({ type: warn ? MessageBarType.warning : MessageBarType.success, text: `${done.join(' ')} 수업은 빠지지 않아 알릴 선생님이 없습니다.` });
  };
  const getBlank = async (k: BlankForm, name: string): Promise<void> => {
    setMsg(undefined);
    try {
      const hint = saveBlob(new Blob([await blankForm(k, today)], { type: HWPX_TYPE }), safeFileName(`${name} (빈 양식).hwpx`), { note: false });
      setMsg({ type: MessageBarType.success, text: `${name} 빈 양식 내려받기를 시작했습니다.${hint ? ` ${hint}` : ''}` });
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `양식을 받지 못했습니다. ${friendlyError(e)}` });
    }
  };
  const bar = msg && (
    <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
      {msg.text}
    </MessageBar>
  );

  if (tell)
    return (
      <>
        {bar}
        <div className={styles.attTold}>
          <b>
            {numOf(tell[0])}번 {tell[0].name}
          </b>{' '}
          {tell.map((x) => (x.what === '결석' ? `${whenText(x)} 결석` : oneLine(x))).join(', ')}
        </div>
        <MyClassNotify
          key={tell.map((x) => x.key).join(',')}
          ctx={ctx}
          preset={{
            student: { id: tell[0].id, name: tell[0].name },
            parts: tell.map((x) => ({ kind: x.what, dates: x.what === '결석' ? schoolDays(x.from, x.to) : [x.from], start: x.p || maxP + 1, periods: missedPeriods(x) })),
            onSent: (got) => {
              // 건마다 그 건이 채팅에 든 선생님 수
              const now = toldNow.current;
              tell.forEach((x) =>
                got
                  .filter((g) => g.items.some((it) => it.kind === x.what && it.date >= x.from && it.date <= x.to))
                  .forEach((g) => {
                    const ids = now[x.key] || (now[x.key] = []);
                    if (ids.indexOf(g.id) < 0) ids.push(g.id);
                  })
              );
              const late = unsaved.current;
              saving.current = saveLog((old) => (late ? putAttendAll(old, tell) : old).map((x) => (now[x.key] ? { ...x, told: now[x.key].length } : x))).then(
                () => {
                  if (!late) return;
                  unsaved.current = false;
                  close('fixed', tell);
                  setDirty(false);
                  setMsg({ type: MessageBarType.success, text: '앞에서 저장하지 못한 것까지 출결 기록에 남겼습니다.' });
                },
                (e) => {
                  const t = friendlyError(e);
                  // 반 파일이 없으면 기록도 없다(서류를 받을 때 이미 알림)
                  if (t === ATTEND_NO_FILE) return;
                  setMsg({
                    type: MessageBarType.warning,
                    text: late
                      ? `채팅은 보냈지만 출결 기록은 아직 저장하지 못했습니다. ${t === ATTEND_NOT_READ ? NOT_READ : t}`
                      : `채팅은 보냈지만 출결 기록에 '보냄' 표시를 남기지 못했습니다. 기록에 '알리기'가 남아 있어도 다시 보내지 않으셔도 됩니다. ${t}`
                  });
                }
              );
            },
            onDone: async () => {
              const late = unsaved.current;
              if (late && saving.current) {
                setMsg({ type: MessageBarType.info, text: '출결 기록을 저장하는 중입니다. 잠시만 기다려 주세요.' });
                await saving.current;
              }
              setTell(undefined);
              if (unsaved.current) {
                // 적은 것이 기록에 없으므로 지우지 않고 입력 화면으로 돌아가 다시 저장하게 한다
                const sent = Object.keys(toldNow.current).length > 0;
                setMsg({
                  type: MessageBarType.warning,
                  text: `아직 출결 기록에 남기지 못했습니다. 아래 '${doc ? '서류만 받기' : '기록만 하기'}'를 다시 눌러 주세요.${sent ? " 알림은 이미 보냈으니 기록에 '알리기'가 보여도 다시 보내지 않으셔도 됩니다." : ''}`
                });
                setView('form');
                return;
              }
              setMsg(undefined);
              // 기록에서 바로 알렸으면 입력 화면에 적던 것은 그대로 둔다
              if (!dirty || late) reset();
              setView('log');
            }
          }}
        />
      </>
    );

  return (
    <>
      {askEl}
      {stayEl}
      <div className={styles.attTop}>
        <Segment items={VIEWS} value={view} onChange={(v) =>
            stay(() => {
              if (v !== view && (v === 'neis' || view === 'neis')) setMsg(undefined);
              setLogBy('date');
              setView(v);
            })
          } />
        <div className={styles.attBlank}>
          <span className={styles.muted}>빈 양식 받기(학생이 직접 쓰는 서류)</span>
          {BLANK_FORMS.map((f) => (
            <button key={f.key} type="button" className={styles.seatMini} onClick={() => getBlank(f.key, f.name)}>
              📥 {f.name}
            </button>
          ))}
        </div>
      </div>
      {view === 'notify' && <MyClassNotify ctx={ctx} />}
      {view === 'neis' && bar}
      {view === 'neis' && (
        <AttendNeis
          ctx={ctx}
          neis={neis}
          saveLog={saveLog}
          teacher={teacher}
          stamp={stamp}
          sealBox={<SealBox s={seal} myName={ctx.myName} name={teacher} place={place} />}
          onLog={() => {
            setLogBy('student');
            setView('log');
          }}
          editing={editing}
          onOpen={async (x, days, mine) => {
            if (days.some((d) => editing.indexOf(d) >= 0)) {
              setView('form');
              return;
            }
            if (!(await canDrop())) return;
            setL(x);
            setAt(0);
            setBase(undefined);
            setOwn(mine);
            setDirty(false);
            setMsg(undefined);
            setOpened({ id: x[0].id, days });
            setView('form');
          }}
          onClose={reset}
        />
      )}
      {view === 'log' && (
        <AttendLog
          key={logBy}
          start={logBy}
          ctx={ctx}
          saveLog={saveLog}
          getDoc={getDoc}
          onNew={startNew}
          onEdit={async (x, i) => {
            if (!(await canDrop())) return;
            setL(x);
            setAt(i);
            setOpened(undefined);
            setBase({ list: x, saved: true, edit: true, neis: { id: x[0].id, days: neis.match.days.filter((d) => neisState(d, x).state === 'have').map((d) => d.key) } });
            setOwn({ wrote: x[0].wrote >= lastDayOf(x) ? 'old' : !!x[0].wrote, seen: !!x[0].seen || x[0].hows.length > 0 });
            setDirty(false);
            setMsg(undefined);
            setView('form');
          }}
          onTell={(x) => {
            setMsg(undefined);
            openTell(x);
          }}
        />
      )}
      {view === 'form' && (
        <fieldset disabled={!!busy} className={styles.attForm} aria-busy={!!busy || undefined}>
          {base && base.saved && (a.id || !other) ? (
            <div className={styles.attTip} style={{ margin: '0 0 10px' }}>
              {other ? (
                <>
                  <b>{a.name} 학생의 새 기록</b>으로 넣습니다. {base.list[0].name} 학생 기록은 그대로 있습니다. 남아 있는 날짜와 사유를 확인해 주세요.
                  {base.edit && ` 앞에서 학생을 잘못 고른 것이면 ${base.list[0].name} 학생 기록은 '출결 기록'에서 지워 주세요.`}{' '}
                </>
              ) : (
                <>
                  ✏️ <b>{base.list[0].name} 학생의 {base.list.map(oneLine).join(', ')} 기록을 고치고 있습니다.</b> 다른 출결을 넣으려면{' '}
                </>
              )}
              <button type="button" className={styles.linkBtn} onClick={startNew}>
                새로 입력하기
              </button>
            </div>
          ) : editing.length > 0 ? (
            <div className={styles.attTip} style={{ margin: '0 0 10px' }}>
              📥 <b>나이스 엑셀에서 가져온 {a.name} 학생의 출결</b>입니다. 고친 뒤 아래에서 받으면 출결 기록에 남습니다.{' '}
              <button type="button" className={styles.linkBtn} onClick={() => setView('neis')}>
                나이스 엑셀로 돌아가기
              </button>
            </div>
          ) : (
            <p className={styles.muted} style={{ margin: '0 0 10px' }}>
              한 번만 넣으면 학교 양식이 채워지고, 그 시간 수업 선생님께 알릴 준비도 됩니다.
            </p>
          )}
          <div className={doc ? styles.attCols : undefined}>
            <div>
              <div className={styles.section}>
                <div className={styles.sectionTitle}>1. 누구인가요?</div>
                <div className={`${styles.pickChips} ${styles.attWide}`} style={{ marginBottom: 0 }}>
                  {ctx.students.map((s) => {
                    const on = s.id === a.id && s.name === a.name;
                    return (
                      <button key={`${s.id}|${s.name}`} type="button" className={on ? styles.pickOn : ''} aria-pressed={on} onClick={() => set({ id: s.id, name: s.name })}>
                        <span className={styles.pickId}>{s.num}</span> {s.name}
                      </button>
                    );
                  })}
                </div>
                <select
                  className={`${styles.seatInput} ${styles.attNarrow}`}
                  aria-label="학생"
                  value={st ? `${st.id}|${st.name}` : ''}
                  onChange={(e) => {
                    const [id, name] = e.target.value.split('|');
                    set({ id: id || '', name: name || '' });
                  }}
                >
                  <option value="">학생을 고르세요</option>
                  {ctx.students.map((s) => (
                    <option key={`${s.id}|${s.name}`} value={`${s.id}|${s.name}`}>
                      {s.num}번 {s.name}
                    </option>
                  ))}
                </select>
                {a.id && !st && (
                  <p className={styles.muted} style={{ margin: '8px 0 0' }}>
                    {numOf(a)}번 {a.name} 학생(지금 반 명단에 없음)
                  </p>
                )}
              </div>
              <div className={styles.section}>
                <div className={styles.sectionTitle}>2. 어떻게 빠지나요?</div>
                <div className={styles.attSegs}>
                  <Segment items={ATTEND_CODES.map((c) => ({ key: c, text: c }))} value={a.code} onChange={(code: AttendCode) => set({ code })} />
                  {l.length > 1 && (
                    <div className={styles.attItems} role="group" aria-label={`넣은 것 ${l.length}건`}>
                      {fit.map((x, i) => (
                        <span key={i} className={`${styles.attItem} ${i === at ? styles.attItemOn : ''}`}>
                          <button type="button" aria-pressed={i === at} onClick={() => setAt(i)}>
                            {i + 1}. {oneLine(x)}
                          </button>
                          <button type="button" className={styles.attItemX} aria-label={`${i + 1}번째 건 빼기`} title="빼기" onClick={() => dropOne(i)}>
                            ✕
                          </button>
                        </span>
                      ))}
                      <small className={styles.muted}>누른 건을 아래에서 고칩니다.</small>
                    </div>
                  )}
                  <Segment items={ATTEND_WHATS.map((w) => ({ key: w, text: w }))} value={a.what} onChange={(what: AttendWhat) => set({ what })} />
                </div>
                <div className={styles.attDates}>
                  <label className={styles.volField}>
                    <span>{a.what === '결석' ? '첫날' : '날짜'}</span>
                    <input type="date" value={a.from} onChange={(e) => e.target.value && set({ from: e.target.value })} />
                  </label>
                  {a.what === '결석' && (
                    <>
                      <label className={styles.volField}>
                        <span>마지막 날</span>
                        <input type="date" value={a.to} min={a.from} onChange={(e) => e.target.value && set({ to: e.target.value })} onBlur={() => a.to < a.from && set({ to: a.from })} />
                      </label>
                      <label className={`${styles.volField} ${styles.attDays}`}>
                        <span>날수</span>
                        <input type="number" min={1} max={200} value={a.days || ''} onChange={(e) => {
                          const n = Math.min(200, Math.max(0, Math.floor(Number(e.target.value)) || 0));
                          setL(l.map((x, k) => (k === at ? { ...x, days: n } : x)));
                          setDirty(true);
                        }} />
                      </label>
                    </>
                  )}
                </div>
                {a.what === '결석' && <p className={styles.attHint}>주말과 공휴일은 뺀 날수입니다. 학교가 쉬는 날이 더 있으면 날수를 고쳐 주세요.</p>}
                {(a.what === '조퇴' || a.what === '지각') && (
                  <div className={styles.attPer}>
                    <span className={styles.muted}>{a.what === '조퇴' ? '몇 교시부터 빠지나요?' : '몇 교시까지 빠졌나요?'}</span>
                    <Segment
                      items={(!a.p || base || opened ? [{ key: 0, text: edgeName({ what: a.what, p: 0 }) }] : []).concat(Array.from({ length: maxP }, (_, i) => ({ key: i + 1, text: `${i + 1}교시` })))}
                      value={a.p}
                      onChange={(p) => set({ p })}
                    />
                  </div>
                )}
                {a.what === '결과' && (
                  <div className={styles.attPer}>
                    <span className={styles.muted}>빠진 교시를 모두 고르세요.</span>
                    <div className={styles.pickChips} style={{ margin: 0 }}>
                      {Array.from({ length: maxP }, (_, i) => i + 1).map((p) => (
                        <button
                          key={p}
                          type="button"
                          className={a.periods.indexOf(p) >= 0 ? styles.pickOn : ''}
                          aria-pressed={a.periods.indexOf(p) >= 0}
                          onClick={() => set({ periods: a.periods.indexOf(p) >= 0 ? a.periods.filter((q) => q !== p) : a.periods.concat(p).sort((x, y) => x - y) })}
                        >
                          {p}교시
                        </button>
                      ))}
                    </div>
                  </div>
                )}
                <button type="button" className={`${styles.seatMini} ${styles.attAdd}`} onClick={addOne}>
                  ＋ 한 건 더 넣기 <small className={styles.muted}>지각과 조퇴를 함께, 조퇴를 여러 번</small>
                </button>
                {note && (
                  <div className={note.level === 'need' ? styles.attNeed : note.level === 'ok' ? styles.attOk : styles.attTip} role={note.level === 'need' ? 'alert' : undefined}>
                    {note.level === 'need' ? '⚠️ ' : note.level === 'ok' ? '✅ ' : '💡 '}
                    {note.text}
                  </div>
                )}
              </div>
              <div className={styles.section}>
                <div className={styles.sectionTitle}>3. {doc ? '서류에 적을 것' : '기록에 적을 것'}</div>
                {a.code === '출석인정' && (
                  <div className={styles.pickChips} style={{ marginTop: 0 }}>
                    {EXCUSED_REASONS.map((r) => (
                      <button key={r.key} type="button" className={r.reason && a.reason === r.reason ? styles.pickOn : ''} onClick={() => set({ reason: r.reason, proofText: r.proof })}>
                        {r.key}
                      </button>
                    ))}
                  </div>
                )}
                <label className={styles.volField}>
                  <span>
                    사유 <small className={styles.muted}>{doc ? '서류와 기록에만 들어가고' : '기록에만 들어가고'} 선생님들께는 가지 않습니다</small>
                  </span>
                  <input type="text" value={a.reason} maxLength={60} placeholder={a.code === '질병' ? '예: 감기로 병원 진료' : ''} onChange={(e) => set({ reason: e.target.value })} />
                </label>
                {a.code === '출석인정' && (
                  <label className={styles.volField} style={{ marginTop: 12 }}>
                    <span>증빙 서류</span>
                    <input type="text" value={a.proofText} maxLength={60} placeholder="예: 진료확인서" onChange={(e) => set({ proofText: e.target.value })} />
                  </label>
                )}
                {a.code === '질병' && (
                  <>
                    <b className={styles.attLabel}>첨부 서류</b>
                    <Checks all={SICK_PROOFS} on={a.proofs} onChange={(proofs) => set({ proofs })} />
                    {a.proofs.indexOf('기타') >= 0 && (
                      <label className={styles.volField}>
                        <span>기타 서류 이름</span>
                        <input type="text" value={a.proofText} maxLength={12} onChange={(e) => set({ proofText: e.target.value })} />
                      </label>
                    )}
                    <b className={styles.attLabel}>보호자와 확인한 방법</b>
                    <Checks all={SICK_HOWS} on={a.hows} onChange={(hows) => set({ hows })} />
                    {a.hows.indexOf('기타') >= 0 && (
                      <label className={styles.volField}>
                        <span>기타 방법</span>
                        <input type="text" value={a.howText} maxLength={16} onChange={(e) => set({ howText: e.target.value })} />
                      </label>
                    )}
                  </>
                )}
                {doc && (
                  <div className={styles.attDates}>
                    {a.code === '질병' && a.hows.length > 0 && (
                      <label className={styles.volField}>
                        <span>확인한 날</span>
                        <input type="date" value={a.seen} onChange={(e) => set({ seen: e.target.value }, { seen: true })} />
                      </label>
                    )}
                    <label className={styles.volField}>
                      <span>신고서 날짜</span>
                      <input type="date" value={a.wrote || wroteOf(a.to, today)} onChange={(e) => e.target.value && set({ wrote: e.target.value }, { wrote: true })} />
                    </label>
                  </div>
                )}
                {doc && <SealBox s={seal} myName={ctx.myName} name={teacher} place={place} />}
                {!doc && <p className={styles.attHint}>{a.code} {a.what}은(는) 학교 서식이 없어 서류 없이 기록과 안내만 합니다.</p>}
              </div>
            </div>
            {doc && (
              <div className={styles.section}>
                <div className={styles.sectionTitle}>
                  채워질 서류 <span className={styles.volTag}>{DOC_NAME[doc]}</span>
                </div>
                <AttendPreview list={fit.map((x) => ({ ...x, wrote: x.wrote || wroteOf(x.to, today) }))} grade={hr.grade} cls={hr.cls} num={a.id ? numOf(a) : undefined} teacher={teacher} seal={stamp} />
                <p className={styles.attHint}>
                  <b className={styles.docFill}>파란 글자</b>를 앱이 채웁니다. <mark className={styles.docWait}>노란 칸</mark>은 도장이나 서명 자리라 비워 둡니다. 받는 파일은 학교 양식 그대로입니다.
                </p>
              </div>
            )}
          </div>
          {bar}
          <div className={`${styles.section} ${styles.attGo}`}>
            <button type="button" className={styles.folderBtn} disabled={!!busy || !a.id} onClick={() => finish(false)}>
              {doc ? '📄 서류만 받기' : '📋 기록만 하기'}
            </button>
            <span className={styles.muted}>{busy || (a.id ? '기록은 저장되고, 보낼 분은 다음 화면에서 확인합니다' : '학생을 고르면 누를 수 있습니다')}</span>
            <button type="button" className={styles.volGo} disabled={!!busy || !a.id} onClick={() => finish(true)}>
              {doc ? '📄 서류 받고 선생님께 알리기 →' : '📋 기록하고 선생님께 알리기 →'}
            </button>
          </div>
        </fieldset>
      )}
      {view === 'log' && bar}
    </>
  );
}

/** 우리 반 출결 기록 */
function AttendLog(p: {
  ctx: IMyClassCtx;
  saveLog: (fn: (l: IAttend[]) => IAttend[]) => Promise<void>;
  getDoc: (l: IAttend[]) => Promise<string>;
  onNew: () => void;
  /** 처음 보기(학생별이면 모든 달) */
  start: 'date' | 'student';
  /** 한 서류에 든 건들과 그 가운데 누른 건의 자리 */
  onEdit: (l: IAttend[], at: number) => void;
  onTell: (l: IAttend[]) => void;
}): React.ReactElement {
  const { ctx } = p;
  const log = React.useMemo(() => attendLogOf(ctx.detail), [ctx.detail]);
  const months = attendMonths(log.list);
  const [month, setMonth] = React.useState(p.start === 'student' ? 'all' : '');
  const [by, setBy] = React.useState<'date' | 'student'>(p.start);
  const m = month === 'all' || months.indexOf(month) >= 0 ? month : months[0] || 'all';
  const list = log.list.filter((a) => m === 'all' || a.from.slice(0, 7) === m).sort((x, y) => (x.from < y.from ? 1 : x.from > y.from ? -1 : x.id < y.id ? -1 : 1));
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<Msg | undefined>();
  const [ask, askEl] = useConfirm();
  const run = async (key: string, f: () => Promise<string | undefined>): Promise<void> => {
    setBusy(key);
    setMsg(undefined);
    try {
      const t = await f();
      if (t) setMsg({ type: MessageBarType.success, text: t });
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };
  useLeaveGuard(!!busy, 'attendLog');
  if (!ctx.detail && !ctx.detailErr) return <Spinner size={SpinnerSize.medium} label="기록을 불러오는 중..." />;
  if (!ctx.detail || ctx.detail.state !== 'ok')
    return (
      <MessageBar messageBarType={MessageBarType.info} isMultiline>
        {ctx.detail ? ATTEND_NO_FILE : '우리 반 학생 정보 파일을 읽지 못해 기록을 보여 드리지 못합니다. 위의 ‘다시 시도’를 눌러 주세요.'}
      </MessageBar>
    );
  const label = m === 'all' ? `${ctx.year}학년도` : `${Number(m.slice(0, 4))}년 ${Number(m.slice(5, 7))}월`;
  const excel = (): Promise<void> =>
    run('excel', async () => {
      const buf = await textWorkbook([{ name: '출결 기록', rows: attendExport(list), widths: [22, 8, 10, 10, 8, 12, 30, 16, 18, 12], filter: true }]);
      saveBlob(new Blob([buf], { type: XLSX_TYPE }), safeFileName(`${ctx.hr.grade}-${ctx.hr.cls} 출결 기록 ${label}.xlsx`));
      return undefined;
    });
  const row = (a: IAttend): React.ReactElement => {
    const d = docOf(a.code);
    const pr = proofState(a);
    const set = groupOf(log.list, a);
    return (
      <tr key={a.key}>
        <td>{whenText(a)}</td>
        <td>
          <b>
            {Number(a.id.slice(-2))} {a.name}
          </b>
        </td>
        <td>{a.code}</td>
        <td>{a.what}</td>
        <td>{spanText(a)}</td>
        <td>
          {d ? (
            <button type="button" className={styles.seatMini} disabled={!!busy} onClick={() => run(a.key, () => p.getDoc(set))}>
              📄 {DOC_NAME[d]}
              {set.length > 1 ? ` (${set.length}건 함께)` : ''}
            </button>
          ) : (
            <span className={styles.muted}>서식 없음</span>
          )}
        </td>
        <td>
          {pr && (
            <button
              type="button"
              className={`${styles.attState} ${pr.level === 'ok' ? styles.volTagOk : pr.level === 'need' ? styles.volTagBad : styles.volTagWarn}`}
              disabled={!!busy}
              title={a.got ? '누르면 아직 안 받은 것으로 바꿉니다' : '서류를 받았으면 누르세요'}
              onClick={() => run(a.key, () => p.saveLog((l) => l.map((x) => (set.some((y) => y.key === x.key) ? { ...x, got: !a.got } : x))).then(() => undefined))}
            >
              {pr.text}
            </button>
          )}
        </td>
        <td>
          {a.told ? (
            `${a.told}분 보냄`
          ) : edgeName(a) ? (
            <span className={styles.muted}>빠진 수업 없음</span>
          ) : (
            <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => p.onTell(set.filter((x) => !x.told && !edgeName(x)))}>
              알리기
            </button>
          )}
        </td>
        <td className={styles.attRowBtns}>
          <button type="button" className={styles.linkBtn} disabled={!!busy} onClick={() => p.onEdit(set, set.indexOf(a))}>
            고치기
          </button>
          <button
            type="button"
            className={`${styles.linkBtn} ${styles.dangerLink}`}
            disabled={!!busy}
            onClick={async () => {
              if (await ask(`${a.name} 학생의 ${whenText(a)} ${a.what} 기록을 지웁니다.\n• 지운 기록은 되살릴 수 없습니다.\n• 이미 받은 서류와 보낸 안내는 그대로입니다.`, '지우기', { safe: true }))
                await run(a.key, () => p.saveLog((l) => l.filter((x) => x.key !== a.key)).then(() => '기록을 지웠습니다.'));
            }}
          >
            지우기
          </button>
        </td>
      </tr>
    );
  };
  return (
    <div className={styles.section}>
      {askEl}
      <div className={styles.attTop}>
        <div className={styles.sectionTitle} style={{ margin: 0 }}>
          우리 반 출결 기록 <span className={styles.muted}>{list.length}건</span>
        </div>
        <div className={styles.attBlank}>
          {log.list.length > 0 && (
            <Segment
              items={[
                { key: 'date', text: '날짜순' },
                { key: 'student', text: '학생별' }
              ]}
              value={by}
              onChange={setBy}
            />
          )}
          {months.length > 0 && (
            <select className={styles.seatInput} style={{ width: 'auto' }} aria-label="볼 달" value={m} onChange={(e) => setMonth(e.target.value)}>
              {months.map((x) => (
                <option key={x} value={x}>
                  {Number(x.slice(0, 4))}년 {Number(x.slice(5, 7))}월
                </option>
              ))}
              <option value="all">전체</option>
            </select>
          )}
          <button type="button" className={styles.seatMini} disabled={!!busy || !list.length} onClick={excel}>
            📊 엑셀로 받기
          </button>
          <button type="button" className={styles.volGo} onClick={p.onNew}>
            ✏️ 새로 입력
          </button>
        </div>
      </div>
      {log.broken && <p className={styles.badText}>학생 정보 파일의 &apos;출결&apos; 시트 머리글을 알아볼 수 없어 기록을 보여 드리지 못합니다. 파일을 열어 확인해 주세요.</p>}
      {log.rest.length > 0 && <p className={styles.badText}>읽지 못한 줄이 {log.rest.length}줄 있습니다. 지우지 않고 그대로 두었습니다.</p>}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {!log.broken && !list.length && <p className={styles.muted}>아직 적은 출결이 없습니다. &apos;출결 입력&apos;에서 서류를 받으면 여기에 쌓입니다.</p>}
      {list.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={`${styles.table} ${styles.attTable}`}>
            <thead>
              <tr>
                <th>날짜</th>
                <th>학생</th>
                <th>구분</th>
                <th>종류</th>
                <th>교시·날수</th>
                <th>서류</th>
                <th>증빙</th>
                <th>안내</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {by === 'date'
                ? list.map(row)
                : attendByStudent(list).map((g) => (
                    <React.Fragment key={`${g.id}|${g.name}`}>
                      <tr className={styles.attGroup}>
                        <th colSpan={9} scope="rowgroup">
                          {Number(g.id.slice(-2))}번 {g.name} <span className={styles.muted}>{g.sum}</span>
                        </th>
                      </tr>
                      {g.list.map(row)}
                    </React.Fragment>
                  ))}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.attHint}>
        학생 전화번호와 상담 기록이 있는 우리 반 파일에 함께 저장합니다. 담임 선생님과 관리자만 볼 수 있습니다. 증빙을 받았으면 그 칸을 눌러 &apos;다 받음&apos;으로 바꾸세요. 나이스 출결은 지금처럼 따로 넣어 주세요.
      </p>
    </div>
  );
}
