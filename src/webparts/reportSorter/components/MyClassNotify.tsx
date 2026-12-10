import * as React from 'react';
import { ChatPreview } from './MyClassPreview';
import { Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { appHomonyms, appTeacherNames, homonymLinks, homonymSentNote } from '../services/names';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { Segment } from './LookupView';
import { ATTEND_KINDS, AttendKind, IAttendItem, IAttendRecipient, MAX_ATTEND_DAYS, attendHtml, attendRecipients, dayLabel, idLabel, isMoveKind, weekdaysBetween } from '../services/myClass';
import { addDays } from '../services/duty';
import { RESOLVE_NOTE, resolveTeacher } from '../services/myClassSend';
import type { IMyClassCtx } from './MyClassView';
import { SchedNote } from './MyClassView';
import { currentSchoolYear } from '../services/classify';
import { ISetukAsk, SetukAskStore, buildAsks, mergeAsk } from '../services/setukAsk';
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

export function MyClassNotify({ ctx }: { ctx: IMyClassCtx }): React.ReactElement {
  const { data, graph, sched, hr, tt, clubs, row, teacherNames } = ctx;
  const [kind, setKind] = React.useState<AttendKind>('결석');
  const [picked, setPicked] = React.useState<string[]>([]);
  const [from, setFrom] = React.useState(isoDate());
  const [to, setTo] = React.useState(isoDate());
  const [startP, setStartP] = React.useState(4);
  const [periods, setPeriods] = React.useState<number[]>([1]);
  const [reason, setReason] = React.useState('');
  const [extra, setExtra] = React.useState('');
  /** 전출·전학: 그 학생 세특 작성 부탁을 함께(기본 켬) */
  const [askSetuk, setAskSetuk] = React.useState(true);
  const [setukDue, setSetukDue] = React.useState(addDays(isoDate(), 7));
  const [off, setOff] = React.useState<{ [k: string]: boolean }>({});
  const [busy, setBusy] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  /** 보내기에 성공한 '알림 내용|계정 id'(내용이 바뀌면 자연히 새 알림) */
  const [sentKeys, setSentKeys] = React.useState<{ [k: string]: boolean }>({});
  const [ask, askEl] = useConfirm();
  React.useEffect(() => {
    ctx.needTeachers();
  }, []);
  React.useEffect(() => setPicked([]), [hr.grade, hr.cls]);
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
  const sig = [hr.grade, hr.cls, kind, picked.slice().sort().join(','), from, kind === '결석' ? to : '', kind === '조퇴' ? startP : '', kind === '지각' || kind === '결과' ? periods.join(',') : '', withSetuk ? setukDue : ''].join('|');
  const sent: { [id: string]: boolean } = {};
  Object.keys(sentKeys).forEach((x) => x.indexOf(`${sig}#`) === 0 && (sent[x.slice(sig.length + 1)] = true));

  const needSched = !move;
  const maxP = sched && sched.cls ? sched.cls.periods : 7;
  const allDates = kind === '결석' ? weekdaysBetween(from, to) : [from];
  const dates = allDates;
  const tooLong = kind === '결석' && dates.length >= MAX_ATTEND_DAYS && (to > from ? to : from) > dates[dates.length - 1];
  const pk = (s: { id: string; name: string }): string => `${s.id}|${s.name}`;
  const chosenFull = students.filter((s) => picked.indexOf(pk(s)) >= 0);
  const chosen = chosenFull.map((s) => ({ id: s.id, name: s.name }));
  // 빠진 학생의 학번을 새 학생이 이어 쓰면 수강 과목이 새 학생 것으로 잡힐 수 있다
  const reused = chosenFull.filter((s) => !!s.left && ctx.students.some((x) => x.id === s.id && x.name !== s.name));
  const noPeriod = (kind === '지각' || kind === '결과') && periods.length === 0;
  const badDue = withSetuk && (!/^\d{4}-\d{2}-\d{2}$/.test(setukDue) || setukDue < isoDate());
  const calc = attendRecipients({ kind, students: chosen, dates, from: startP, periods, row: needSched ? row : undefined, tt, clubs, teacherNames, classList: move ? ctx.classListAll : ctx.classList });
  const hom = appHomonyms(data, teacherNames);
  const names = appTeacherNames(data).concat(teacherNames);
  const links = homonymLinks(data.settings);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const k = (name: string, email?: string): string => (email || name).toLowerCase();
  const rows = calc.list.map((r) => ({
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
  const todo = targets.filter((t) => !sent[t.id]);
  const isMe = (t: { id: string; email: string }): boolean => t.id === data.me.id || t.email.toLowerCase() === myMail;
  const rowSent = (res?: { list: { id: string; email: string }[] }): boolean => !!res && res.list.some((t) => !isMe(t)) && res.list.every((t) => sent[t.id] || isMe(t));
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
      from: kind === '조퇴' ? startP : undefined,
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
  const saveAsks = async (sentNow: ITarget[], mySig: string): Promise<{ warn?: string; saved: number; retry?: boolean }> => {
    // 같은 이름 선생님께 함께 간 채팅은 누가 쓸지 몰라 기록하지 않는다(현황이 끝나지 않게)
    const shared = sentNow.filter((t) => t.shared > 0);
    const made = buildAsks({
      at: new Date(),
      grade: hr.grade,
      cls: hr.cls,
      kind,
      due: setukDue,
      from: { name: ctx.myName, email: myMail },
      students: chosenFull.map((s) => ({ id: s.id, name: s.name, date: dates[0] })),
      targets: sentNow.filter((t) => !(t.shared > 0)).map((t) => ({ name: t.name, email: t.email, items: t.r.items }))
    });
    const notes: string[] = [];
    if (shared.length) notes.push(`같은 이름 선생님(${shared.map((t) => t.name).join(', ')})은 현황에 넣지 않았습니다.`);
    const noRec = chosenFull.filter((s) => !made.some((a) => a.student.id === s.id && a.student.name === s.name));
    if (noRec.length) notes.push(`${noRec.map((s) => s.name).join(', ')} 학생은 기록하지 못했습니다(받는 분 계정이나 학번 확인).`);
    if (!made.length) return { warn: notes.length ? notes.join(' ') : undefined, saved: 0 };
    const store = new SetukAskStore(graph, data.settingsLoc);
    // 화면을 다시 열고 같은 학생을 다시 보내도 새 기록을 만들지 않고 이어 쓴다(그 학년도 같은 학생·종류의 최근 부탁)
    // 이미 있는 부탁을 못 읽으면 같은 학생 부탁이 두 개 생길 수 있어 기록을 미룬다('기록만 다시 남기기')
    let existing: ISetukAsk[];
    try {
      existing = (await store.ofClass(hr.grade, hr.cls, currentSchoolYear())).items.map((x) => x.ask);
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
  const [askRetry, setAskRetry] = React.useState<{ sent: ITarget[]; sig: string } | undefined>();
  const retryAsks = async (): Promise<void> => {
    if (!askRetry) return;
    setBusy('세특 부탁 기록을 다시 남기는 중...');
    const r = await saveAsks(askRetry.sent, askRetry.sig);
    setBusy(undefined);
    setAskRetry(r.retry ? askRetry : undefined);
    setResult(r.warn ? { type: MessageBarType.warning, text: r.warn } : { type: MessageBarType.success, text: `세특 부탁 기록을 남겼습니다(${r.saved}명). 세특 부탁 현황 탭에서 봅니다.` });
  };

  const send = async (): Promise<void> => {
    if (!todo.length) return;
    const shared = todo.filter((t) => t.shared > 0).length;
    const who = todo.map((t) => t.name);
    const q = `${kind} 안내를 ${todo.length}분께 보냅니다.\n• 받는 분: ${who.slice(0, 50).join(', ')}${who.length > 50 ? ` 외 ${who.length - 50}분` : ''}${
      shared ? `\n• 같은 이름 선생님께 함께 가는 분이 ${shared}분 있습니다. 가르치지 않는 분은 끄고 보내 주세요.` : ''
    }${withSetuk ? `\n• 세특 작성 부탁(마감 ${dayLabel(setukDue)})을 함께 보냅니다.` : ''}\n• 한 분씩 1:1 채팅으로 가며, 보낸 뒤에는 되돌릴 수 없습니다.`;
    if (!(await ask(q, '알림 보내기'))) return;
    setResult(undefined);
    let ok = 0;
    const failed: string[] = [];
    const mySig = sig;
    const nowSent: { [k: string]: boolean } = {};
    const sentNow: ITarget[] = [];
    let i = 0;
    for (const t of todo) {
      setBusy(`보내는 중... (${++i}/${todo.length})`);
      try {
        await graph.sendOneOnOne(data.me.id, t.id, htmlFor(t));
        nowSent[`${mySig}#${t.id}`] = true;
        sentNow.push(t);
        ok++;
      } catch (e) {
        failed.push(`${t.name}(${friendlyError(e)})`);
      }
    }
    setSentKeys((cur) => ({ ...cur, ...nowSent }));
    let askWarn: string | undefined;
    let askSaved = 0;
    if (withSetuk && sentNow.length) {
      setBusy('세특 부탁 기록을 남기는 중...');
      const r = await saveAsks(sentNow, mySig);
      askWarn = r.warn;
      askSaved = r.saved;
      // 보낸 분 전체를 모아 둔다(기록만 다시 남길 때 씀)
      setAskRetry(r.retry ? { sent: (askRetry && askRetry.sig === mySig ? askRetry.sent : []).concat(sentNow), sig: mySig } : undefined);
    }
    setBusy(undefined);
    // 사용 기록에는 학생 이름·학번 없이 반과 인원만
    audit('myclass', `${kind} 알림${withSetuk ? '+세특 부탁' : ''}`, ok, `${hr.grade}-${hr.cls} 학생 ${chosen.length}명`);
    const askNote = askSaved > 0 ? ' 세특 작성 현황은 세특 부탁 현황 탭에서 봅니다.' : '';
    setResult(
      failed.length || askWarn
        ? {
            type: MessageBarType.warning,
            text: [failed.length ? `${ok}분께 보냈습니다. 보내지 못한 분: ${failed.join(', ')}. 그대로 다시 누르면 못 보낸 분께만 갑니다.` : `${ok}분께 1:1 채팅으로 보냈습니다.`, askWarn || '']
              .filter((x) => !!x)
              .join(' ') + askNote
          }
        : { type: MessageBarType.success, text: `${ok}분께 1:1 채팅으로 보냈습니다. NEIS 출결은 따로 입력해 주세요.${askNote}` }
    );
  };

  return (
    <>
      {askEl}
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
          <TextField label={kind === '결석' ? '시작일' : move ? `${kind}일` : '날짜'} type="date" value={from} onChange={(_, v) => setFrom(v || isoDate())} styles={{ root: { width: 170 } }} />
          {kind === '결석' && <TextField label="끝나는 날(하루면 같게)" type="date" value={to} min={from} onChange={(_, v) => setTo(v || from)} styles={{ root: { width: 170 } }} />}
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
        {weekend && <p className={styles.muted}>고른 날이 주말이라 수업이 없습니다.</p>}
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
      <div className={styles.section}>
        <div className={styles.sectionTitle}>4. 받는 선생님 확인</div>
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
        {calc.unknownSlots.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            선생님을 모르는 교시가 있어 빠집니다(수강 명단에 그 블록 수업이 없음):{' '}
            {calc.unknownSlots.map((u) => `${idLabel(u.id)} ${dayLabel(u.date)} ${u.period}교시 ${u.subject}`).join(', ')}
          </MessageBar>
        )}
        {calc.noClass.length > 0 && needSched && <p className={styles.muted}>수업이 없는 날: {calc.noClass.join(', ')}</p>}
        {picked.length > 0 && move && ctx.teachers && rows.length === 0 && <p className={styles.badText}>고른 학생의 수업·동아리 선생님을 찾지 못했습니다.</p>}
        {picked.length > 0 && needSched && (
          <p className={styles.muted} style={{ margin: '0 0 6px' }}>
            수업 변경(보강·교체)은 반영되지 않습니다. 바뀐 시간이 있으면 원래 선생님을 끄고 채팅 보내기로 바뀐 선생님께 따로 알려 주세요.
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
                  const done = rowSent(res);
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
        {todo.length > 0 && !noPeriod && !badDue && <ChatPreview from={ctx.myName} items={todo.map((t) => ({ key: t.id, name: t.name, html: htmlFor(t) }))} title="보낼 채팅 미리 보기" />}
        {result && (
          <MessageBar messageBarType={result.type} isMultiline onDismiss={() => setResult(undefined)}>
            {result.text}
          </MessageBar>
        )}
        {askRetry && (
          <div style={{ marginTop: 8 }}>
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => retryAsks()}>
              🔁 기록만 다시 남기기
            </button>
          </div>
        )}
        {picked.length > 0 && (
          <div style={{ marginTop: 8 }}>
            <PrimaryButton text={busy || `📣 ${todo.length}분께 알림 보내기`} disabled={!!busy || !todo.length || noPeriod || badDue} onClick={() => send()} />
          </div>
        )}
      </div>
    </>
  );
}
