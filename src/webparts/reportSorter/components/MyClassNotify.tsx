import * as React from 'react';
import { ChatPreview } from './MyClassPreview';
import { useLeaveGuard } from './useLeaveGuard';
import { Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import { appHomonyms, appTeacherNames, homonymLinks, homonymSentNote } from '../services/names';
import { fitEnd, isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { ATTEND_KINDS, AttendKind, IAttendItem, IAttendRecipient, MAX_ATTEND_DAYS, attendHtml, attendRecipients, dayLabel, idLabel, isMoveKind, notEnrolled, weekdaysBetween } from '../services/myClass';
import { addDays } from '../services/duty';
import { KR_HOLIDAYS } from '../services/holidays';
import { RESOLVE_NOTE, resolveTeacher } from '../services/myClassSend';
import { ITeacher, searchTeachers } from '../services/teachers';
import type { IMyClassCtx } from './MyClassView';
import { SchedNote } from './MyClassView';
import { IAskSnapshot, ISetukAsk, SetukAskStore, askSnapshot, asksFromSnapshot, joinAskSnapshot, mergeAsk } from '../services/setukAsk';
import { featureLink } from '../services/enrollment';

/** 계정 하나에 갈 알림(같은 계정이 두 줄에 잡히면 내용을 합친다) */
interface ITarget {
  id: string;
  name: string;
  email: string;
  r: IAttendRecipient;
  shared: number;
  /** 이 계정이 들어 있는 줄 열쇠 */
  rows: string[];
}

/** 못 보낸 분 묶음: 같은 내용(sig)으로 보내려던 분과 그분께 갈 글 */
interface IFailedGroup {
  sig: string;
  kind: AttendKind;
  withSetuk: boolean;
  /** 세특 부탁 기록에 쓸 보낸 때 값 */
  base: { grade: number; cls: number; kind: string; due: string; students: { id: string; name: string; date?: string }[] };
  /** maybe = 응답이 끊겨 이미 받았을 수 있음(다시 보내기 전에 묻는다, R3G-1) */
  list: { t: ITarget; html: string; maybe?: boolean }[];
}

function mergeItems(a: IAttendItem[], b: IAttendItem[]): IAttendItem[] {
  const out = a.map((x) => ({ ...x, periods: x.periods.slice() }));
  for (const it of b) {
    const same = out.find((x) => x.id === it.id && x.date === it.date && x.kind === it.kind);
    if (!same) out.push({ ...it, periods: it.periods.slice() });
    else it.periods.forEach((p) => !same.periods.some((q) => q.period === p.period && q.subject === p.subject) && same.periods.push(p));
  }
  out.forEach((x) => x.periods.sort((p, q) => (p.period || 0) - (q.period || 0)));
  return out;
}

/** b의 교시가 모두 a에 들어 있는지(이미 보낸 내용인지) */
const covers = (a: IAttendItem[], b: IAttendItem[]): boolean =>
  b.every((it) => a.some((x) => x.id === it.id && x.date === it.date && x.kind === it.kind && it.periods.every((p) => x.periods.some((q) => q.period === p.period && q.subject === p.subject))));

/** 출결 서류 화면에서 이어서 알릴 때 정해 온 것(사유는 넘기지 않는다: 선생님들께 가지 않게) */
export interface IAttendPart {
  kind: AttendKind;
  /** 빠지는 날(주말·공휴일 뺀 것) */
  dates: string[];
  /** 조퇴: 이 교시부터 */
  start: number;
  /** 지각·결과: 빠지는 교시 */
  periods: number[];
}
export interface IAttendPreset {
  student: { id: string; name: string };
  /** 한 번에 넣은 건들(지각과 조퇴 등) */
  parts: IAttendPart[];
  /** 받은 분(계정)마다 채팅에 든 출결 */
  onSent: (got: { id: string; items: IAttendItem[] }[]) => void;
  onDone: () => void;
}
/** 보강·교체로 바뀐 선생님을 손으로 더한 것 */
interface IMoreTeacher {
  name: string;
  email: string;
  date: string;
  period: number;
  kind: AttendKind;
}

export function MyClassNotify({ ctx, preset }: { ctx: IMyClassCtx; preset?: IAttendPreset }): React.ReactElement {
  const { data, graph, sched, hr, tt, clubs, row, teacherNames } = ctx;
  const [kind, setKind] = React.useState<AttendKind>(preset ? preset.parts[0].kind : '결석');
  const [picked, setPicked] = React.useState<string[]>(preset ? [`${preset.student.id}|${preset.student.name}`] : []);
  const [from, setFrom] = React.useState((preset && preset.parts[0].dates[0]) || isoDate());
  const [to, setTo] = React.useState(isoDate());
  const [startP, setStartP] = React.useState(4);
  const [periods, setPeriods] = React.useState<number[]>([1]);
  const [reason, setReason] = React.useState('');
  const [more, setMore] = React.useState<IMoreTeacher[]>([]);
  const [adding, setAdding] = React.useState(false);
  const [extra, setExtra] = React.useState('');
  /** 전출·전학: 그 학생 세특 작성 부탁을 함께(기본 켬) */
  const [askSetuk, setAskSetuk] = React.useState(true);
  const [setukDue, setSetukDue] = React.useState(addDays(isoDate(), 7));
  const [off, setOff] = React.useState<{ [k: string]: boolean }>({});
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy, 'classNotify');
  const [result, setResult] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  /** 보내기에 성공한 '알림 내용#계정 id'와 그분께 간 교시(내용이 바뀌거나 교시를 더하면 자연히 새 알림) */
  const [sentKeys, setSentKeys] = React.useState<{ [k: string]: IAttendItem[] }>({});
  /** 이미 보낸 학생과 그때의 사유·덧붙일 말: 다른 학생으로 바꾸면 비운다(앞 학생 사유가 다음 학생 선생님들께 가지 않게, R5E-2와 같음) */
  const sentText = React.useRef<{ who: string; reason: string; extra: string } | undefined>();
  const whoKey = [`${hr.grade}-${hr.cls}`].concat(picked.slice().sort()).join(',');
  React.useEffect(() => {
    const was = sentText.current;
    if (!was || was.who === whoKey) return;
    sentText.current = undefined;
    setReason((x) => (x === was.reason ? '' : x));
    setExtra((x) => (x === was.extra ? '' : x));
  }, [whoKey]);
  const [ask, askEl] = useConfirm();
  React.useEffect(() => {
    ctx.needTeachers();
  }, []);
  React.useEffect(() => {
    if (!preset) setPicked([]);
  }, [hr.grade, hr.cls]);
  // 보내는 동안 고른 내용을 바꿔도 '보냄' 표시가 엉뚱한 알림에 붙지 않게 내용 서명을 열쇠에 넣는다
  const move = isMoveKind(kind);
  const withSetuk = move && askSetuk;
  // 전출·전학은 학적변동에 이미 빠진 학생(최근 14일)도 고를 수 있게
  const students = move ? ctx.notifyStudents : ctx.students;
  // 종류를 바꿔(전출·전학 ↔ 다른 것) 목록에서 사라진 학생(빠진 학생 등)은 고른 것에서 뺀다.
  // 다시 불러오는 동안 목록이 잠깐 줄어도 고른 것은 그대로 둔다(종류가 바뀔 때만)
  const studentsRef = React.useRef(students);
  studentsRef.current = students;
  React.useEffect(() => {
    const ok = studentsRef.current.map((s) => `${s.id}|${s.name}`);
    setPicked((cur) => (cur.every((k) => ok.indexOf(k) >= 0) ? cur : cur.filter((k) => ok.indexOf(k) >= 0)));
  }, [move]);
  const sig = [preset ? JSON.stringify(preset.parts) : '', hr.grade, hr.cls, kind, picked.slice().sort().join(','), from, kind === '결석' ? fitEnd(from, to) : '', kind === '조퇴' ? startP : '', kind === '지각' || kind === '결과' ? periods.join(',') : '', withSetuk ? setukDue : ''].join('|');
  const sent: { [id: string]: IAttendItem[] } = {};
  Object.keys(sentKeys).forEach((x) => x.indexOf(`${sig}#`) === 0 && (sent[x.slice(sig.length + 1)] = sentKeys[x]));

  const needSched = !move;
  const maxP = sched && sched.cls ? sched.cls.periods : 7;
  // 끝나는 날이 시작일보다 앞이면 끝나는 날 = 시작일(10회차: 조용히 뒤바꾸지 않음)
  const toEff = fitEnd(from, to);
  const weekdays = weekdaysBetween(from, toEff);
  const parts: IAttendPart[] = preset
    ? preset.parts.map((x) => ({ ...x, dates: x.dates.slice(0, MAX_ATTEND_DAYS) }))
    : [{ kind, dates: kind === '결석' ? weekdays.filter((d) => !KR_HOLIDAYS[d]) : [from], start: startP, periods }];
  const dates = ([] as string[]).concat(...parts.map((x) => x.dates)).filter((d, i, all) => all.indexOf(d) === i).sort();
  /** 알리는 것의 이름: '조퇴', 여러 가지면 '지각·조퇴' */
  const kindName = parts.map((x) => x.kind).filter((x, i, all) => all.indexOf(x) === i).join('·');
  const tooLong = preset ? preset.parts.some((x) => x.dates.length > MAX_ATTEND_DAYS) : kind === '결석' && weekdays.length >= MAX_ATTEND_DAYS && toEff > weekdays[weekdays.length - 1];
  const pk = (s: { id: string; name: string }): string => `${s.id}|${s.name}`;
  const chosenFull = students.filter((s) => picked.indexOf(pk(s)) >= 0);
  const chosen = chosenFull.map((s) => ({ id: s.id, name: s.name, formalName: s.formalName }));
  // 빠진 학생의 학번을 새 학생이 이어 쓰면 수강 과목이 새 학생 것과 섞여 잡힐 수 있다(수강 명단에서 못 찾은 학생은 noEnroll로 알린다)
  const reused = chosenFull.filter((s) => !!s.left && !notEnrolled(tt, s) && ctx.students.some((x) => x.id === s.id && x.name !== s.name));
  /** 수강 명단에서 (학번·이름으로) 찾지 못한 전출·전학 학생: 선택 과목 선생님이 빠졌다고 알린다 */
  const noEnroll = move ? chosenFull.filter((s) => notEnrolled(tt, s)).map((s) => s.name) : [];
  const noPeriod = (kind === '지각' || kind === '결과') && periods.length === 0;
  const badDue = withSetuk && (!/^\d{4}-\d{2}-\d{2}$/.test(setukDue) || setukDue < isoDate());
  const calcs = parts.map((x) => attendRecipients({ kind: x.kind, students: chosen, dates: x.dates, from: x.start, periods: x.periods, row: needSched ? row : undefined, tt, clubs, teacherNames, classList: move ? ctx.classListAll : ctx.classList }));
  const calc = {
    unknownSlots: ([] as typeof calcs[0]['unknownSlots']).concat(...calcs.map((c) => c.unknownSlots)),
    noClass: ([] as string[]).concat(...calcs.map((c) => c.noClass)).filter((x, i, all) => all.indexOf(x) === i)
  };
  const hom = appHomonyms(data, teacherNames);
  const names = appTeacherNames(data).concat(teacherNames);
  const links = homonymLinks(data.settings);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const k = (name: string, email?: string): string => (email || name).toLowerCase();
  // 손으로 더한 선생님(보강·교체): 이미 있는 분이면 그 줄에 교시만 더한다
  const list: IAttendRecipient[] = [];
  const addTo = (r: IAttendRecipient, items: IAttendItem[]): void => {
    const same = list.find((x) => (r.email && x.email ? x.email.toLowerCase() === r.email.toLowerCase() : x.name === r.name));
    if (same) {
      same.items = mergeItems(same.items, items);
      if (!same.email) same.email = r.email;
    } else list.push({ ...r, items: mergeItems([], items) });
  };
  calcs.forEach((c, i) => c.list.forEach((r) => {
    const items = r.items.map((it) => (it.kind === '조퇴' ? { ...it, from: parts[i].start } : it));
    if (i) addTo(r, items);
    else list.push({ ...r, items: mergeItems([], items) });
  }));
  more.forEach((m) => {
    const st = chosen[0];
    if (!st) return;
    const part = parts.find((x) => x.kind === m.kind && x.dates.indexOf(m.date) >= 0);
    addTo({ name: m.name, email: m.email, items: [] }, [
      { id: st.id, name: st.name, date: m.date, kind: m.kind, periods: [{ period: m.period, subject: '보강·교체' }], ...(m.kind === '조퇴' && part ? { from: part.start } : {}) }
    ]);
  });
  const rows = list.map((r) => ({
    r,
    key: k(r.name, r.email),
    res: ctx.teachers ? resolveTeacher(r.name, r.email, { teachers: ctx.teachers, hom, names, homerooms: data.homerooms, links, allowShared: true }) : undefined
  }));
  // 계정마다 하나로(같은 이름 묶음 줄 + 본인 줄이 겹쳐도 한 번에 합쳐 보냄)
  const targets: ITarget[] = [];
  for (const x of rows) {
    if (!x.res || off[x.key]) continue;
    for (const t of x.res.list) {
      if (t.email.toLowerCase() === myMail || t.id === data.me.id) continue;
      const cur = targets.find((y) => y.id === t.id);
      if (cur) {
        cur.r = { ...cur.r, items: mergeItems(cur.r.items, x.r.items) };
        if (x.res.state === 'shared') cur.shared = Math.max(cur.shared, x.res.list.length);
        cur.rows.push(x.key);
      } else
        targets.push({
          id: t.id,
          name: t.name,
          email: t.email,
          r: { ...x.r, name: x.res.state === 'shared' ? t.name : x.r.name, items: mergeItems([], x.r.items) },
          shared: x.res.state === 'shared' ? x.res.list.length : 0,
          rows: [x.key]
        });
    }
  }
  const todo = targets.filter((t) => !sent[t.id] || !covers(sent[t.id], t.r.items));
  // 보내기 전에 적은 말이 있으면 떠날 때 묻는다(모두 보냈으면 묻지 않음)
  useLeaveGuard((!!extra.trim() || !!reason.trim()) && !(!todo.length && Object.keys(sent).length > 0) && 'dirty', 'classNotify');
  const isMe = (t: { id: string; email: string }): boolean => t.id === data.me.id || t.email.toLowerCase() === myMail;
  const rowSent = (r: IAttendRecipient, res?: { list: { id: string; email: string }[] }): boolean =>
    !!res && res.list.some((t) => !isMe(t)) && res.list.every((t) => isMe(t) || (!!sent[t.id] && covers(sent[t.id], r.items)));
  const rowMe = (res?: { list: { id: string; email: string }[] }): boolean => !!res && res.list.length > 0 && res.list.every(isMe);
  const weekend = needSched && dates.length === 0;

  const toggleStudent = (k: string): void => setPicked(picked.indexOf(k) >= 0 ? picked.filter((x) => x !== k) : picked.concat(k));
  const togglePeriod = (p: number): void => setPeriods(periods.indexOf(p) >= 0 ? periods.filter((x) => x !== p) : periods.concat(p).sort((a, b) => a - b));

  // 보낼 때와 미리 보기가 같은 글을 쓰게 한 곳에서 만든다
  const htmlFor = (t: ITarget): string =>
    attendHtml(t.r, {
      by: `${hr.grade}학년 ${hr.cls}반`,
      appName: ctx.appName,
      reason,
      extra,
      sharedNote: t.shared ? homonymSentNote(t.shared) : undefined,
      setukDue: withSetuk ? setukDue : undefined,
      doneLink: withSetuk ? featureLink(ctx.appLink, 'today') : undefined,
      // 같은 이름 선생님께 함께 가는 채팅은 기록하지 않으니 '작성했어요' 안내도 빼고 담임께 직접 알리게
      noDoneHint: t.shared > 0
    });
  // 같은 내용으로 다시 보낼 때(못 보낸 분께만) 세특 부탁 기록을 새로 만들지 않고 받는 분만 더한다
  const asksRef = React.useRef<{ [k: string]: ISetukAsk }>({});
  const remember = (k: string, a: ISetukAsk): void => {
    asksRef.current[k] = a;
  };
  // 보낸 때의 내용(snap)으로만 기록한다: 보낸 뒤 화면에서 학생·종류·마감·날짜를 바꿔도 다른 내용이 기록되지 않게(C-3)
  const saveAsks = async (snap: IAskSnapshot): Promise<{ warn?: string; saved: number; retry?: boolean }> => {
    const mySig = snap.sig;
    // 같은 이름 선생님께 함께 간 채팅은 누가 쓸지 몰라 기록하지 않는다(현황이 끝나지 않게)
    const shared = snap.targets.filter((t) => t.shared > 0);
    // 명단 학년도를 적어 둔다(C-9)
    const made = asksFromSnapshot(snap, new Date()).map((a) => ({ ...a, year: ctx.year }));
    const notes: string[] = [];
    if (shared.length) notes.push(`같은 이름 선생님(${shared.map((t) => t.name).join(', ')})은 현황에 넣지 않았습니다.`);
    const noRec = snap.students.filter((s) => !made.some((a) => a.student.id === s.id && a.student.name === s.name));
    if (noRec.length) notes.push(`${noRec.map((s) => s.name).join(', ')} 학생은 기록하지 못했습니다(받는 분 계정이나 학번 확인).`);
    if (!made.length) return { warn: notes.length ? notes.join(' ') : undefined, saved: 0 };
    const store = new SetukAskStore(graph, data.settingsLoc);
    // 화면을 다시 열고 같은 학생을 다시 보내도 새 기록을 만들지 않고 이어 쓴다(그 학년도 같은 학생·종류의 최근 부탁)
    // 이미 있는 부탁을 못 읽으면 같은 학생 부탁이 두 개 생길 수 있어 기록을 미룬다('기록만 다시 남기기')
    let existing: ISetukAsk[];
    try {
      existing = (await store.ofClass(snap.grade, snap.cls, ctx.year)).items.map((x) => x.ask);
    } catch (e) {
      notes.push(`세특 부탁 기록을 남기지 못했습니다(${friendlyError(e)}). 아래 '기록만 다시 남기기'를 눌러 주세요.`);
      return { warn: notes.join(' '), saved: 0, retry: true };
    }
    const findOld = (a: ISetukAsk): ISetukAsk | undefined =>
      existing.find((x) => x.student.id === a.student.id && x.student.name === a.student.name && x.kind === a.kind);
    const fails: string[] = [];
    let saved = 0;
    for (const a of made) {
      const k = `${mySig}#${a.student.id}|${a.student.name}`;
      try {
        const old = asksRef.current[k] || findOld(a);
        if (old) {
          const m = mergeAsk(old, a);
          fails.push(...(await store.extend(m.ask)).failed);
          remember(k, m.ask);
        } else {
          const r = await store.create([a]);
          fails.push(...r.failed);
          remember(k, a);
        }
        saved++;
      } catch (e) {
        fails.push(`${a.student.name}(${friendlyError(e)})`);
      }
    }
    if (fails.length) notes.push(`세특 부탁 기록을 일부 남기지 못했습니다: ${fails.join(', ')}. 아래 '기록만 다시 남기기'를 눌러 주세요(채팅은 다시 가지 않습니다).`);
    return { warn: notes.length ? notes.join(' ') : undefined, saved, retry: fails.length > 0 };
  };


  // 채팅은 갔는데 세특 부탁 기록만 실패했을 때: 채팅 없이 기록만 다시
  const [askRetry, setAskRetry] = React.useState<IAskSnapshot | undefined>();
  const retryAsks = async (): Promise<void> => {
    if (!askRetry) return;
    setBusy('세특 부탁 기록을 다시 남기는 중...');
    const r = await saveAsks(askRetry);
    setBusy(undefined);
    setAskRetry(r.retry ? askRetry : undefined);
    setResult(r.warn ? { type: MessageBarType.warning, text: r.warn } : { type: MessageBarType.success, text: `세특 부탁 기록을 남겼습니다(${r.saved}명). 세특 부탁 현황 탭에서 봅니다.` });
  };

  /** 못 보낸 분: 보낸 때의 채팅 글·세특 부탁 내용 그대로 묶어 둔다(화면을 바꾼 뒤 다시 보내도 같은 내용이 가게, C-3) */
  const [failedSends, setFailedSends] = React.useState<IFailedGroup[]>([]);

  /** 받는 분마다 정해 둔 글(list)을 보내고, 세특 부탁이면 보낸 때 내용으로 기록한다. rest = 같은 묶음에서 이번에 다시 보내지 않아 그대로 남길 분. 보낸 수를 돌려준다 */
  const deliver = async (g: IFailedGroup, label: string, rest: IFailedGroup['list'] = []): Promise<number> => {
    setResult(undefined);
    let ok = 0;
    const failed: string[] = [];
    const left: IFailedGroup['list'] = [];
    const nowSent: { [k: string]: IAttendItem[] } = {};
    const sentNow: ITarget[] = [];
    let i = 0;
    for (const f of g.list) {
      setBusy(`보내는 중... (${++i}/${g.list.length})`);
      try {
        await graph.sendOneOnOne(data.me.id, f.t.id, f.html);
        nowSent[`${g.sig}#${f.t.id}`] = f.t.r.items;
        sentNow.push(f.t);
        ok++;
      } catch (e) {
        failed.push(`${f.t.name}(${chatFailText(e)})`);
        left.push({ ...f, maybe: f.maybe || mayHaveArrived(e) });
      }
    }
    setSentKeys((cur) => {
      const next = { ...cur };
      Object.keys(nowSent).forEach((x) => (next[x] = mergeItems(cur[x] || [], nowSent[x])));
      return next;
    });
    if (preset && ok) preset.onSent(sentNow.map((t) => ({ id: t.id, items: t.r.items })));
    // 같은 내용 묶음은 이번 결과로 바꾸고, 다른 내용 묶음은 그대로 둔다
    const keep = rest.concat(left);
    setFailedSends((cur) => cur.filter((x) => x.sig !== g.sig).concat(keep.length ? [{ ...g, list: keep }] : []));
    let askWarn: string | undefined;
    let askSaved = 0;
    if (g.withSetuk && sentNow.length) {
      setBusy('세특 부탁 기록을 남기는 중...');
      const snap = askSnapshot({
        sig: g.sig,
        ...g.base,
        from: { name: ctx.myName, email: myMail },
        targets: sentNow.map((t) => ({ name: t.name, email: t.email, shared: t.shared, items: t.r.items }))
      });
      const r = await saveAsks(snap);
      askWarn = r.warn;
      askSaved = r.saved;
      // 보낸 분 전체를 보낸 때 내용 그대로 모아 둔다(기록만 다시 남길 때 씀)
      // 이번 기록이 다 됐어도 전에 못 남긴 기록(있으면)은 그대로 남겨 둔다
      setAskRetry((cur) => (r.retry ? joinAskSnapshot(cur, snap) : cur));
    }
    setBusy(undefined);
    // 사용 기록에는 학생 이름·학번 없이 반과 인원만
    audit('myclass', `${label}${g.withSetuk ? '+세특 부탁' : ''}`, ok, `${g.base.grade}-${g.base.cls} 학생 ${g.base.students.length}명`);
    const askNote = askSaved > 0 ? ' 세특 작성 현황은 세특 부탁 현황 탭에서 봅니다.' : '';
    setResult(
      failed.length || askWarn
        ? {
            type: MessageBarType.warning,
            text: [failed.length ? `${ok}분께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}. ${left.some((f) => !f.maybe) ? "아래 '못 보낸 분께 다시 보내기'를 누르면 처음 보낸 내용 그대로 그분들께만 갑니다." : ''}${left.some((f) => f.maybe) ? `${left.some((f) => !f.maybe) ? ' ' : ''}이미 갔을 수 있는 분은 Teams 채팅에서 확인한 뒤, 받지 못한 것이 맞으면 아래 '확인이 필요한 분께 보내기'를 눌러 주세요.` : ''}` : `${ok}분께 1:1 채팅으로 보냈습니다.`, askWarn || '']
              .filter((x) => !!x)
              .join(' ') + askNote
          }
        : { type: MessageBarType.success, text: `${ok}분께 1:1 채팅으로 보냈습니다. NEIS 출결은 따로 입력해 주세요.${askNote}` }
    );
    return ok;
  };

  const send = async (): Promise<void> => {
    if (!todo.length) return;
    const shared = todo.filter((t) => t.shared > 0).length;
    // 같은 내용으로 보내다 응답이 끊긴 분은 이미 받았을 수 있다(R3G-1)
    const again = failedSends.find((x) => x.sig === sig);
    const isMaybe = (id: string): boolean => !!again && again.list.some((f) => f.t.id === id && f.maybe);
    const unsure = todo.filter((t) => isMaybe(t.id));
    const who = todo.map((t) => t.name);
    const q = `${kindName} 안내를 ${todo.length}분께 보냅니다.\n• 받는 분: ${who.slice(0, 50).join(', ')}${who.length > 50 ? ` 외 ${who.length - 50}분` : ''}${
      shared ? `\n• 같은 이름 선생님께 함께 가는 분이 ${shared}분 있습니다. 가르치지 않는 분은 끄고 보내 주세요.` : ''
    }${withSetuk ? `\n• 세특 작성 부탁(마감 ${dayLabel(setukDue)})을 함께 보냅니다.` : ''}\n• 한 분씩 1:1 채팅으로 가며, 보낸 뒤에는 되돌릴 수 없습니다.${unsure.length ? `\n• ⚠ ${maybeAskText(unsure.map((t) => t.name))}` : ''}`;
    if (!(await ask(q, unsure.length ? '그래도 보내기' : '알림 보내기'))) return;
    // 보내기를 누른 때의 글·학생·종류·마감을 묶는다(보내는 사이·보낸 뒤 화면을 바꿔도 이 값으로 보내고 기록)
    const ok = await deliver(
      {
        sig,
        kind,
        withSetuk,
        base: { grade: hr.grade, cls: hr.cls, kind, due: setukDue, students: chosenFull.map((s) => ({ id: s.id, name: s.name, date: dates[0] })) },
        list: todo.map((t) => ({ t, html: htmlFor(t) })).map((f) => (isMaybe(f.t.id) ? { ...f, maybe: true } : f))
      },
      `${kind} 알림`
    );
    if (ok) sentText.current = { who: whoKey, reason, extra };
  };

  /** 확실히 못 받은 분(maybe 아님) / 이미 받았을 수 있어 확인이 필요한 분(maybe)만 추린 묶음 */
  const failedOf = (maybe: boolean): IFailedGroup[] => failedSends.map((g) => ({ ...g, list: g.list.filter((f) => !!f.maybe === maybe) })).filter((g) => g.list.length > 0);
  const countOf = (gs: IFailedGroup[]): number => gs.reduce((m, g) => m + g.list.length, 0);
  /** 못 보낸 분께 보낸 때의 글 그대로 다시 보내기(지금 화면 값은 쓰지 않음) */
  const resendFailed = async (maybe: boolean): Promise<void> => {
    const groups = failedOf(maybe);
    const n = groups.reduce((m, g) => m + g.list.length, 0);
    if (!n) return;
    const who = ([] as string[]).concat(...groups.map((g) => g.list.map((f) => f.t.name)));
    const q = `처음 보낸 내용 그대로 못 보낸 ${n}분께 다시 보냅니다.\n• 받는 분: ${who.slice(0, 50).join(', ')}${who.length > 50 ? ` 외 ${who.length - 50}분` : ''}\n• 지금 화면에서 바꾼 학생·날짜·마감은 쓰지 않습니다.\n• 보낸 뒤에는 되돌릴 수 없습니다.${maybe ? `\n• ⚠ ${maybeAskText(who)}` : ''}`;
    if (!(await ask(q, maybe ? '그래도 보내기' : '다시 보내기'))) return;
    for (const g of groups) await deliver(g, `${g.kind} 알림 다시 보내기`, ([] as IFailedGroup['list']).concat(...failedOf(!maybe).filter((x) => x.sig === g.sig).map((x) => x.list)));
  };

  return (
    <>
      {askEl}
      {/* 보내는 동안 입력을 모두 잠근다(C-18: 보내는 중에 바꾸어 내용이 섞이지 않게) */}
      <fieldset disabled={!!busy} aria-busy={!!busy || undefined} style={{ border: 0, padding: 0, margin: 0, minWidth: 0 }}>
      {preset ? (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>덧붙일 말(선택)</div>
          <TextField ariaLabel="덧붙일 말(선택)" multiline rows={2} value={extra} onChange={(_, v) => setExtra((v || '').slice(0, 1000))} placeholder="없으면 비워 두세요" />
          <p className={styles.muted} style={{ margin: '6px 0 0' }}>질병·출석인정 같은 구분과 사유는 선생님들께 보내지 않습니다.</p>
        </div>
      ) : (
      <>
      <div className={styles.section}>
        <div className={styles.sectionTitle}>1. 무엇을 알릴까요?</div>
        <Segment items={ATTEND_KINDS.map((a) => ({ key: a.key, text: `${a.icon} ${a.key}` }))} value={kind} onChange={setKind} />
        <p className={styles.muted} style={{ margin: '6px 0 0' }}>
          {ATTEND_KINDS.find((a) => a.key === kind)!.help}
        </p>
      </div>
      <div className={styles.section}>
        <div className={styles.sectionTitle}>2. 학생 고르기 {picked.length > 0 && <span className={styles.muted}>({picked.length}명)</span>}</div>
        <div className={styles.pickChips} style={{ marginBottom: 0 }}>
          {students.map((s) => (
            <button key={pk(s)} type="button" className={picked.indexOf(pk(s)) >= 0 ? styles.pickOn : ''} onClick={() => toggleStudent(pk(s))} aria-pressed={picked.indexOf(pk(s)) >= 0}>
              <span className={styles.pickId}>{s.num}</span> {s.name}
              {s.left && <span className={styles.pickTag}> ({s.left.src === '담임' ? '반에서 뺌' : `${s.left.kind}${s.left.date ? ` ${dayLabel(s.left.date)}` : ''}`})</span>}
              {s.leaving && <span className={styles.pickTag}> ({s.leaving.kind} 예정)</span>}
            </button>
          ))}
        </div>
      </div>
      <div className={styles.section}>
        <div className={styles.sectionTitle}>3. 날짜{kind === '조퇴' || kind === '지각' || kind === '결과' ? '·교시' : ''}</div>
        {needSched && ctx.schedErr && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            시간표를 읽지 못해 교시별 선생님을 알 수 없습니다: {ctx.schedErr} <Link onClick={ctx.retry}>다시 시도</Link>
          </MessageBar>
        )}
        {!needSched && <SchedNote ctx={ctx} />}
        {needSched && !sched && !ctx.schedErr && <Spinner size={SpinnerSize.small} label="시간표를 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
        <div className={styles.filterRow} style={{ alignItems: 'flex-end' }}>
          <TextField label={kind === '결석' ? '시작일' : move ? `${kind}일` : '날짜'} type="date" value={from} onChange={(_, v) => {
              // 시작일을 끝나는 날보다 뒤로 바꾸면 끝나는 날도 시작일로 맞춘다(10회차)
              const f = v || isoDate();
              setFrom(f);
              setTo((t) => fitEnd(f, t));
            }} styles={{ root: { width: 170 } }} />
          {kind === '결석' && (
            <TextField
              label="끝나는 날(하루면 같게)"
              type="date"
              value={to}
              min={from}
              onChange={(_, v) => setTo(v || from)}
              // 키보드로 연도를 한 자씩 치는 중에는 그대로 두고, 칸을 떠날 때 시작일보다 앞이면 시작일로 맞춘다(계산은 늘 toEff)
              onBlur={() => setTo((t) => fitEnd(from, t))}
              styles={{ root: { width: 170 } }}
            />
          )}
        </div>
        {kind === '조퇴' && (
          <div style={{ marginTop: 8 }}>
            <span className={styles.muted}>몇 교시부터 빠지나요? </span>
            <Segment items={Array.from({ length: maxP }, (_, i) => ({ key: i + 1, text: `${i + 1}교시` }))} value={startP} onChange={setStartP} />
          </div>
        )}
        {(kind === '지각' || kind === '결과') && (
          <div className={styles.pickChips} style={{ marginTop: 8 }}>
            {Array.from({ length: maxP }, (_, i) => i + 1).map((p) => (
              <button key={p} type="button" className={periods.indexOf(p) >= 0 ? styles.pickOn : ''} onClick={() => togglePeriod(p)} aria-pressed={periods.indexOf(p) >= 0}>
                {p}교시
              </button>
            ))}
          </div>
        )}
        {noPeriod && <p className={styles.badText}>교시를 하나 이상 골라 주세요.</p>}
        {needSched && dates.length > 0 && <p className={styles.muted}>알릴 날: {dates.map(dayLabel).join(', ')}</p>}
        {tooLong && <p className={styles.badText}>한 번에 평일 {MAX_ATTEND_DAYS}일까지만 알립니다. 그 뒤 날짜는 나눠서 보내 주세요.</p>}
        {weekend && <p className={styles.muted}>고른 날이 주말이나 공휴일이라 수업이 없습니다.</p>}
        {needSched && sched && !row && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            시간표에서 {hr.grade}학년 {hr.cls}반을 찾지 못해 교시별 선생님을 알 수 없습니다.
          </MessageBar>
        )}
        {move && (
          <div className={styles.setukAsk}>
            <label className={styles.enCheck}>
              <input type="checkbox" checked={askSetuk} onChange={(e) => setAskSetuk(e.target.checked)} /> ✍️ 이 학생 세특 작성도 함께 부탁하기
            </label>
            {askSetuk && (
              <div className={styles.filterRow} style={{ alignItems: 'flex-end', marginTop: 4 }}>
                <TextField label="세특 마감일" type="date" value={setukDue} min={isoDate()} onChange={(_, v) => setSetukDue(v || setukDue)} styles={{ root: { width: 170 } }} />
                <span className={styles.muted} style={{ paddingBottom: 6 }}>
                  선생님마다 맡은 과목·동아리 세특을 {dayLabel(setukDue)}까지 써 달라는 부탁이 같은 채팅에 붙습니다.
                </span>
              </div>
            )}
            {badDue && <p className={styles.badText}>세특 마감일이 오늘보다 앞입니다. 날짜를 확인해 주세요.</p>}
          </div>
        )}
        <TextField label="사유(적으면 함께 보냄, 비워 두면 보내지 않음)" value={reason} onChange={(_, v) => setReason((v || '').slice(0, 100))} placeholder="예: 질병, 체험학습" />
        <TextField label="덧붙일 말(선택)" multiline rows={2} value={extra} onChange={(_, v) => setExtra((v || '').slice(0, 1000))} />
      </div>
      </>
      )}
      </fieldset>
      <div className={styles.section}>
        <div className={styles.sectionTitle}>{preset ? '이 선생님들께 알릴까요?' : '4. 받는 선생님 확인'}</div>
        {preset && ctx.schedErr && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            시간표를 읽지 못해 교시별 선생님을 알 수 없습니다: {ctx.schedErr} <Link onClick={ctx.retry}>다시 시도</Link>
          </MessageBar>
        )}
        {preset && !sched && !ctx.schedErr && <Spinner size={SpinnerSize.small} label="시간표를 불러오는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
        {preset && sched && !row && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            시간표에서 {hr.grade}학년 {hr.cls}반을 찾지 못해 교시별 선생님을 알 수 없습니다. 아래 &apos;선생님 더하기&apos;로 넣을 수 있습니다.
          </MessageBar>
        )}
        {preset && tooLong && <p className={styles.badText}>한 번에 {MAX_ATTEND_DAYS}일까지만 알립니다. 그 뒤 날짜는 &apos;알림만 보내기&apos;에서 나눠 보내 주세요.</p>}
        {preset && dates.length === 0 && <p className={styles.muted}>고른 날이 주말이나 공휴일이라 수업이 없습니다.</p>}
        {picked.length === 0 && <p className={styles.muted}>학생을 고르면 그 학생 수업에 들어가는 선생님이 나옵니다.</p>}
        {picked.length > 0 && !ctx.teachers && !ctx.teacherErr && <Spinner size={SpinnerSize.small} label="선생님 계정을 찾는 중..." />}
        {picked.length > 0 && ctx.teacherErr && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            선생님 계정 목록을 읽지 못했습니다. {ctx.teacherErr}
          </MessageBar>
        )}
        {reused.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            빠진 {reused.map((s) => `${s.num}번 ${s.name}`).join(', ')} 학생과 같은 번호를 지금 다른 학생이 씁니다. 수업 선생님이 새 학생 기준으로 잡혔을 수 있으니 받는 분을 확인해 주세요.
          </MessageBar>
        )}
        {noEnroll.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            수강 명단에서 {noEnroll.join(', ')} 학생을 찾지 못해(번호나 이름이 다름) 선택 과목 선생님이 빠졌을 수 있습니다. 빠진 분께는 따로 알려 주세요.
          </MessageBar>
        )}
        {calc.unknownSlots.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            선생님을 모르는 교시가 있어 빠집니다(수강 명단에 그 학생의 블록 수업이 없거나 번호나 이름이 다름):{' '}
            {calc.unknownSlots.map((u) => `${idLabel(u.id)} ${dayLabel(u.date)} ${u.period}교시 ${u.subject}`).join(', ')}
          </MessageBar>
        )}
        {calc.noClass.length > 0 && needSched && <p className={styles.muted}>수업이 없는 날: {calc.noClass.join(', ')}</p>}
        {picked.length > 0 && move && ctx.teachers && rows.length === 0 && <p className={styles.badText}>고른 학생의 수업·동아리 선생님을 찾지 못했습니다.</p>}
        {picked.length > 0 && needSched && (
          <p className={styles.muted} style={{ margin: '0 0 6px' }}>
            {preset
              ? '수업 변경(보강·교체)은 반영되지 않습니다. 바뀐 시간이 있으면 원래 선생님을 끄고 바뀐 선생님을 더해 주세요.'
              : '수업 변경(보강·교체)은 반영되지 않습니다. 바뀐 시간이 있으면 원래 선생님을 끄고 채팅 보내기로 바뀐 선생님께 따로 알려 주세요.'}
          </p>
        )}
        {ctx.teachers && rows.length > 0 && (
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={{ width: 40 }}>보냄</th>
                  <th>선생님</th>
                  <th>학생·{move ? '과목' : '날짜·교시'}</th>
                  <th>상태</th>
                </tr>
              </thead>
              <tbody>
                {rows.map(({ r, res, key }) => {
                  const can = !!res && res.list.length > 0;
                  const done = rowSent(r, res);
                  const me = rowMe(res);
                  return (
                    <tr key={key}>
                      <td>
                        <input
                          type="checkbox"
                          aria-label={`${r.name} 선생님께 보내기`}
                          checked={can && !off[key] && !done && !me}
                          disabled={!can || done || me || !!busy}
                          onChange={(e) => setOff({ ...off, [key]: !e.target.checked })}
                        />
                      </td>
                      <td className={styles.nameCell}>
                        <b>{r.name}</b>
                      </td>
                      <td>
                        {r.items.map((it, i) => (
                          <div key={i}>
                            {it.name}{' '}
                            <span className={styles.muted}>
                              {isMoveKind(it.kind) ? it.periods.map((p) => p.subject).join(', ') : `${dayLabel(it.date)} ${it.periods.map((p) => `${p.period}교시 ${p.subject}`).join(', ')}`}
                            </span>
                          </div>
                        ))}
                      </td>
                      <td>
                        {me ? (
                          <span className={styles.muted}>본인(보내지 않음)</span>
                        ) : done ? (
                          <span className={styles.okText}>✓ 보냄</span>
                        ) : res && res.state !== 'ok' ? (
                          <span className={res.list.length ? styles.muted : styles.badText}>{RESOLVE_NOTE[res.state]}</span>
                        ) : (
                          <span className={styles.muted}>보낼 차례</span>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
        {preset && ctx.teachers && dates.length > 0 && (
          adding ? (
            <MoreTeacher
              teachers={ctx.teachers}
              slots={([] as IMoreSlot[]).concat(
                ...parts.map((x) =>
                  x.dates.map((date) => ({
                    date,
                    kind: x.kind,
                    periods: x.kind === '지각' || x.kind === '결과' ? x.periods : Array.from({ length: maxP }, (_, i) => i + 1).filter((n) => x.kind !== '조퇴' || n >= x.start)
                  }))
                )
              )}
              onAdd={(m) => {
                setMore((l) => l.concat(m));
                setAdding(false);
              }}
              onClose={() => setAdding(false)}
            />
          ) : (
            <div style={{ margin: '8px 0' }}>
              <button type="button" className={styles.seatMini} disabled={!!busy} onClick={() => setAdding(true)}>
                ＋ 선생님 더하기
              </button>
              {more.length > 0 && (
                <button type="button" className={styles.linkBtn} style={{ marginLeft: 10 }} disabled={!!busy} onClick={() => setMore([])}>
                  더한 선생님 {more.length}분 빼기
                </button>
              )}
            </div>
          )
        )}
        {todo.length > 0 && !noPeriod && !badDue && <ChatPreview from={ctx.myName} items={todo.map((t) => ({ key: t.id, name: t.name, html: htmlFor(t) }))} title="보낼 채팅 미리 보기" />}
        {result && (
          <MessageBar messageBarType={result.type} isMultiline onDismiss={() => setResult(undefined)}>
            {result.text}
          </MessageBar>
        )}
        {countOf(failedOf(false)) > 0 && (
          <div style={{ marginTop: 8 }}>
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => resendFailed(false)}>
              🔁 못 보낸 분께 다시 보내기({countOf(failedOf(false))}분, 처음 보낸 내용 그대로)
            </button>
          </div>
        )}
        {countOf(failedOf(true)) > 0 && (
          <div style={{ marginTop: 8 }}>
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => resendFailed(true)}>
              🔁 확인이 필요한 {countOf(failedOf(true))}분께 보내기(처음 보낸 내용 그대로)
            </button>
          </div>
        )}
        {askRetry && (
          <div style={{ marginTop: 8 }}>
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => retryAsks()}>
              🔁 기록만 다시 남기기
            </button>
          </div>
        )}
        {picked.length > 0 && (
          <div className={styles.attGo}>
            {preset && (
              <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={preset.onDone}>
                {Object.keys(sent).length ? '마치기' : '알리지 않고 마치기'}
              </button>
            )}
            <PrimaryButton text={busy || `📣 ${todo.length}분께 알림 보내기`} disabled={!!busy || !todo.length || noPeriod || badDue} onClick={() => send()} />
          </div>
        )}
      </div>
    </>
  );
}

/** 보강·교체로 바뀐 선생님 한 분 더하기 */
interface IMoreSlot {
  date: string;
  kind: AttendKind;
  periods: number[];
}
function MoreTeacher(p: { teachers: ITeacher[]; slots: IMoreSlot[]; onAdd: (m: IMoreTeacher) => void; onClose: () => void }): React.ReactElement {
  const [at, setAt] = React.useState(0);
  const slot = p.slots[at] || p.slots[0];
  const [own, setPeriod] = React.useState(0);
  const period = slot.periods.indexOf(own) >= 0 ? own : slot.periods[0] || 1;
  /** 종류가 섞여 있으면 날짜 옆에 종류도 적는다 */
  const mixed = p.slots.some((x) => x.kind !== p.slots[0].kind);
  const [q, setQ] = React.useState('');
  const found = searchTeachers(p.teachers, q).slice(0, 8);
  return (
    <div className={styles.attMore}>
      {p.slots.length > 1 && (
        <label className={styles.volField}>
          <span>날짜</span>
          <select value={at} onChange={(e) => setAt(Number(e.target.value))}>
            {p.slots.map((x, i) => (
              <option key={i} value={i}>
                {dayLabel(x.date)}
                {mixed ? ` ${x.kind}` : ''}
              </option>
            ))}
          </select>
        </label>
      )}
      <label className={styles.volField}>
        <span>교시</span>
        <select value={period} onChange={(e) => setPeriod(Number(e.target.value))}>
          {slot.periods.map((n) => (
            <option key={n} value={n}>
              {n}교시
            </option>
          ))}
        </select>
      </label>
      <label className={styles.volField}>
        <span>선생님 이름</span>
        <input type="text" value={q} maxLength={20} placeholder="이름을 적으면 나옵니다" onChange={(e) => setQ(e.target.value)} />
      </label>
      <button type="button" className={styles.seatMini} onClick={p.onClose}>
        닫기
      </button>
      {q.trim() && (
        <div className={styles.attFound}>
          {found.map((t) => (
            <button key={t.id} type="button" className={styles.seatMini} onClick={() => p.onAdd({ name: t.name, email: t.email, date: slot.date, kind: slot.kind, period })}>
              ＋ {t.name} <span className={styles.muted}>{t.dept || t.email}</span>
            </button>
          ))}
          {!found.length && <span className={styles.muted}>그 이름의 선생님을 찾지 못했습니다.</span>}
        </div>
      )}
    </div>
  );
}
