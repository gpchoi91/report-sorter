import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';

import { friendlyError } from '../services/graph';
import { failName } from '../services/limits';

import { ITeacher } from '../services/teachers';

import { audit } from '../services/audit';

import { dueLabel } from '../services/circular';

import { featureState } from '../services/config';
import { ITrainDept, ITrainPerson, ITrainState, ITraining, TITLE_MAX, checkTraining, endOutsideYear, isGone, isTarget, newTrainingId, nextNo, remindDays, statusOf, trainingHtml } from '../services/training';

import { RecipientPicker, useSavedGroups } from './RecipientPicker';
import { useSubjects } from './useSubjects';
import { fitEnd } from '../services/dates';

import { Sheet, useSheetClose } from './Sheet';

import { ICtx, IRow, lower, userIdOf, rowsFor, armReminders, todoRows } from './TrainingParts';

// ---------------------------------------------------------------- 연수 등록·고치기

export function TrainingEditor(p: { ctx: ICtx; depts: ITrainDept[]; dept: string; orig?: ITraining; onClose: () => void; onSaved: (s: ITrainState, text: string) => void }): React.ReactElement {
  const { ctx } = p;
  // 등록 도중(첨부·독촉·채팅) 실패해도 이미 만든 연수는 '고치기'로 이어서 저장한다(같은 연수가 두 개 생기지 않게)
  const [made, setMade] = React.useState<ITraining | undefined>();
  // 일부 실패 뒤 다시 누를 때: 이미 안내를 받은 분·이미 올린 첨부는 건너뛴다(U-31)
  const noticed = React.useRef(new Set<string>());
  const uploaded = React.useRef(new Map<File, { name: string; url: string; size: number }>());
  const orig = p.orig || made;
  const [deptId, setDeptId] = React.useState(orig ? orig.deptId : p.dept);
  const [title, setTitle] = React.useState(orig ? orig.title : '');
  const [required, setRequired] = React.useState(orig ? orig.required : true);
  const [start, setStart] = React.useState(orig ? orig.start || '' : ctx.today < `${ctx.year}-03-01` ? `${ctx.year}-03-01` : ctx.today);
  const [end, setEnd] = React.useState(orig ? orig.end : '');
  // 고칠 때는 연수 자신의 학년도, 새로 등록할 때는 지금 보는 학년도
  const tYear = orig && orig.year ? orig.year : ctx.year;
  const [desc, setDesc] = React.useState(orig ? orig.desc || '' : '');
  const [link, setLink] = React.useState(orig ? orig.link || '' : '');
  const [target, setTarget] = React.useState<'all' | 'pick'>(orig ? orig.target : 'all');
  const [picked, setPicked] = React.useState<string[]>(() => (orig && orig.people ? orig.people.map((x) => x.id) : []));
  const [files, setFiles] = React.useState<File[]>([]);
  // 다음 학년도로 미리 등록할 때는 안내 채팅을 기본으로 끈다(3월에 명단이 바뀌므로 그때 보내도록)
  const [notify, setNotify] = React.useState(!p.orig && !(ctx.today < `${ctx.year}-03-01`));
  const [remind, setRemind] = React.useState(p.orig ? !!(p.orig.remindDates && p.orig.remindDates.length) : true);
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [done, setDone] = React.useState<string | undefined>();
  const input = React.useRef<HTMLInputElement>(null);
  const groups = useSavedGroups(ctx.data.me.id);
  // 교과별 보기: '고른 선생님'을 눌렀을 때만 시간표를 읽는다
  const subjects = useSubjects(ctx.graph, ctx.config, ctx.data, ctx.teachers, target === 'pick');
  const teachers = ctx.teachers || [];
  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  // 고칠 때 명단에서 빠진 분도 대상에서 사라지지 않게 원래 사람을 이어 붙인다
  const origPeople: ITrainPerson[] = (orig && orig.people) || [];
  const people: ITrainPerson[] = picked
    .map((id) => (byId[id] ? { id, name: byId[id].name, email: lower(byId[id].email) } : origPeople.find((x) => x.id === id)))
    .filter((x): x is ITrainPerson => !!x);
  const dept = p.depts.find((d) => d.id === deptId);
  // 기능이 '모두 사용'이 아니면 안내 채팅의 링크를 선생님이 열 수 없다
  const featureMode = featureState(ctx.settings, 'training').mode;
  const notAll = featureMode !== 'all';
  // '모든 선생님' 대상인데 명단이 없으면 안내·독촉이 0명에게 간다
  const noList = !ctx.teachers || !!ctx.teachersErr;
  const draft = { deptId, title: title.trim(), end, start: start || undefined, target, people, link: link.trim() || undefined };
  const problem = checkTraining(draft, ctx.today);
  // 시작일 전 날짜에는 독촉을 걸지 않는다(화면에 보이는 날 = 실제로 거는 날)
  const days = remindDays(end, ctx.today).filter((d) => !start || d >= start);

  /** 대상 선생님(채팅에 씀) */
  const audience = (s: ITrainState): IRow[] =>
    rowsFor(ctx, s).filter((r) => isTarget(s.t, r.email, s.t.target === 'all' ? teachers.map((t) => t.email) : undefined) && lower(r.email) !== ctx.myEmail);

  const save = async (): Promise<void> => {
    if (problem) return;
    if (!orig && !dept) {
      setErr('부서를 찾지 못했습니다. 앱을 닫았다 다시 연 뒤 다시 해 주세요.');
      return;
    }
    if (noList && target === 'all') {
      setErr("선생님 명단을 아직 읽지 못해 저장하지 않았습니다. 명단을 다 읽은 뒤(못 읽었으면 위 '다시 시도'를 누른 뒤) 다시 저장해 주세요.");
      return;
    }
    setBusy(true);
    setErr(undefined);
    const notes: string[] = [];
    let last: ITrainState | undefined;
    try {
      let s: ITrainState;
      if (!orig) {
        const id = newTrainingId(ctx.myEmail);
        const t: ITraining = {
          id,
          year: ctx.year,
          deptId,
          deptName: (dept as ITrainDept).name,
          no: nextNo(
            // 지난 학년도에서 넘어와 함께 보이는 연수는 번호에 세지 않는다
            ctx.list.filter((x) => x.t.year === ctx.year).map((x) => x.t),
            deptId
          ),
          title: title.trim(),
          required,
          start: start || undefined,
          end,
          desc: desc.trim() || undefined,
          link: link.trim() || undefined,
          target,
          people: target === 'pick' ? people : undefined,
          by: ctx.myName,
          byEmail: ctx.myEmail,
          at: new Date().toISOString()
        };
        setStep({ text: 'SharePoint 폴더를 만들고 저장하는 중...' });
        s = await ctx.store.create(t);
        last = s;
        setMade(s.t);
        ctx.update(s);
      } else {
        setStep({ text: '저장하는 중...' });
        const oldTitle = orig.title;
        s = await ctx.store.patch(orig, (l) => ({
          ...l,
          title: title.trim(),
          required,
          start: start || undefined,
          end,
          desc: desc.trim() || undefined,
          link: link.trim() || undefined,
          target,
          people: target === 'pick' ? people : undefined,
          updatedBy: ctx.myName,
          updatedAt: new Date().toISOString()
        }));
        last = s;
        if (oldTitle !== s.t.title) {
          setStep({ text: '연수증 폴더·파일 이름 바꾸는 중...' });
          const f = await ctx.store.renameCerts(s.t, oldTitle, ctx.myEmail);
          if (f.folderFailed) notes.push('SharePoint 폴더 이름은 바꾸지 못했습니다(같은 이름 폴더가 있거나 열려 있었을 수 있음).');
          if (f.failed) notes.push(`파일 ${f.failed}개는 이름을 바꾸지 못했습니다(열려 있었을 수 있음).`);
          if (f.listFailed) notes.push('연수증 파일 목록을 읽지 못해 이미 낸 파일 이름은 바꾸지 못했습니다.');
          // 폴더 열기 주소가 옛 주소로 남지 않게
          const fo = f.folder;
          // eslint-disable-next-line require-atomic-updates
          if (fo && (fo.folderUrl !== s.t.folderUrl || fo.folderPath !== s.t.folderPath)) s = await ctx.store.patch(s.t, (l) => ({ ...l, ...fo }));
        }
      }
      // 첨부
      if (files.length) {
        const up: { name: string; url: string; size: number }[] = [];
        for (let i = 0; i < files.length; i++) {
          setStep({ text: `첨부 올리는 중 (${i + 1}/${files.length}) ${files[i].name}` });
          let u = uploaded.current.get(files[i]);
          if (!u) {
            u = await ctx.store.uploadAttachment(s.t, files[i].name, await files[i].arrayBuffer());
            uploaded.current.set(files[i], u);
          }
          up.push(u);
        }
        // 이미 붙은 첨부(같은 주소)는 다시 붙이지 않는다(R15C-4: 저장 결과를 모른 채 다시 적용돼도 한 번만)
        // eslint-disable-next-line require-atomic-updates
        s = await ctx.store.patch(s.t, (l) => {
          const have = (l.files || []).map((f) => f.url);
          const more = up.filter((f) => have.indexOf(f.url) < 0);
          return more.length ? { ...l, files: (l.files || []).concat(more) } : undefined;
        });
        setFiles([]);
        if (!p.orig) setMade(s.t);
      }
      ctx.update(s);
      // 예약 독촉: 마감일·대상·켜기가 바뀌었을 때만 다시 건다(제목만 고쳤는데 수백 건을 지웠다 걸지 않게)
      const oldDays = (orig && orig.remindDates) || [];
      const want = remind ? days : [];
      const sameTarget = !!orig && orig.target === s.t.target && JSON.stringify((orig.people || []).map((x) => x.email).sort()) === JSON.stringify((s.t.people || []).map((x) => x.email).sort());
      // 마감한 연수는 독촉을 다시 걸지 않는다(남은 예전 독촉은 지운다)
      if (s.t.closed && oldDays.some((d) => d >= ctx.today)) {
        setStep({ text: '남은 예약 독촉 지우는 중...' });
        await ctx.reminders.clear(s.t.id, oldDays.filter((d) => d >= ctx.today)).catch(() => notes.push('남은 예약 독촉을 다 지우지 못했습니다.'));
      }
      const redo = !s.t.closed && (!orig || !sameTarget || orig.end !== s.t.end || (orig.start || '') !== (s.t.start || '') || JSON.stringify(oldDays) !== JSON.stringify(want) || orig.title !== s.t.title);
      let reserved = 0;
      if (redo) {
        /** 예전 독촉이 남아 있을 수 있는 날(다 지웠으면 뺌): 걸린 것을 읽지 못하면 이 날은 걸지 않는다 */
        let armed = oldDays.concat(s.t.remindDates || []);
        if (oldDays.some((d) => d >= ctx.today)) {
          setStep({ text: '예전 예약 독촉 지우는 중...' });
          await ctx.reminders.clear(s.t.id, oldDays.filter((d) => d >= ctx.today)).then(
            () => (armed = armed.filter((d) => oldDays.indexOf(d) < 0)),
            () => notes.push('예전 예약 독촉을 다 지우지 못했습니다.')
          );
        }
        // 걸 날을 먼저 적어 둔다(중간에 끊겨도 나중에 지울 수 있게)
        // eslint-disable-next-line require-atomic-updates
        if (JSON.stringify(want) !== JSON.stringify(s.t.remindDates || [])) s = await ctx.store.patch(s.t, (l) => ({ ...l, remindDates: want }));
        if (want.length) {
          const who = todoRows(ctx, s);
          const r = await armReminders(ctx, s.t, who, want, (n, total) => setStep({ text: `예약 독촉 거는 중 (${n}/${total})`, pct: n / total }), armed);
          reserved = r.ok;
          if (r.failed) notes.push(`예약 독촉 ${r.failed}건을 걸지 못했습니다.`);
        }
      } else if (want.length && !s.t.closed) {
        // 바뀐 것이 없어도 명단이 바뀌었을 수 있다(3월 전입 등): 아직 안 걸린 분만 채운다(이미 걸린 독촉은 armReminders가 건너뜀)
        const r = await armReminders(ctx, s.t, todoRows(ctx, s), want, (n, total) => setStep({ text: `예약 독촉 확인 중 (${n}/${total})`, pct: n / total }));
        if (r.failed) notes.push(`예약 독촉 ${r.failed}건을 걸지 못했습니다.`);
        reserved = 1;
      }
      ctx.update(s);
      // 안내 채팅
      let sent = 0;
      const failed: string[] = [];
      if (notify) {
        const who = audience(s).filter((r) => statusOf(s, r.email) !== 'exempt' && !noticed.current.has(`${s.t.id}|${r.email.toLowerCase()}`));
        for (let i = 0; i < who.length; i++) {
          const r = who[i];
          setStep({ text: `안내 채팅 보내는 중 (${i + 1}/${who.length}) ${r.name} 선생님`, pct: (i + 1) / who.length });
          try {
            const uid = r.id || (await userIdOf(ctx, r));
            if (!uid) throw new Error('계정 없음');
            await ctx.graph.sendOneOnOne(ctx.data.me.id, uid, trainingHtml({ t: s.t, kind: 'notice', name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(s.t.id) }));
            noticed.current.add(`${s.t.id}|${r.email.toLowerCase()}`);
            sent++;
          } catch (e) {
            failed.push(failName(r.name, e));
          }
        }
      }
      audit('training', orig ? '연수 고침' : '연수 등록', 1, s.t.title.slice(0, 40));
      const text = [
        orig ? `'${s.t.title}' 연수를 고쳤습니다.` : `'${s.t.title}' 연수를 등록하고 SharePoint 폴더를 만들었습니다.`,
        notify ? `안내 채팅 ${sent}명${failed.length ? `(못 보낸 분: ${failed.join(', ')})` : ''}.` : '',
        reserved ? `예약 독촉: ${days.map(dueLabel).join(', ')} 아침.` : '',
        ...notes
      ]
        .filter(Boolean)
        .join(' ');
      setDone(text);
      setMade(undefined);
      p.onSaved(s, text);
      p.onClose();
    } catch (e) {
      // 그사이 지운 연수는 목록에 되살리지 않는다
      if (last && orig && !isGone(e)) ctx.update(last);
      setErr(
        isGone(e)
          ? '그사이 다른 분이 이 연수를 지웠습니다.'
          : last && orig
            ? `저장은 됐지만 마무리하지 못했습니다: ${friendlyError(e)} 저장을 다시 누르면 이어서 합니다.`
            : made || (!p.orig && ctx.list.some((x) => x.t.byEmail === ctx.myEmail && x.t.title === title.trim()))
            ? `연수는 등록했지만 마무리하지 못했습니다: ${friendlyError(e)} 저장을 다시 누르면 이어서 합니다.`
            : `저장하지 못했습니다: ${friendlyError(e)}`
      );
    } finally {
      setStep(undefined);
      setBusy(false);
    }
  };

  const textOf = (v?: string): string => (v || '').trim();
  const typed = files.length > 0 || textOf(title) !== textOf(orig && orig.title) || textOf(desc) !== textOf(orig && orig.desc) || textOf(link) !== textOf(orig && orig.link);
  const [close, closeEl] = useSheetClose(typed, p.onClose);

  return (
    <Sheet title={p.orig ? `✏️ ${p.orig.no}. ${p.orig.title} 수정` : '＋ 연수 등록'} onClose={close} busy={busy} width={900}>
      {groups.el}
      {notAll && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 10 } }}>
          선생님들이 아직 이 기능을 열 수 없습니다({featureMode === 'managers' ? '관리자·담당자만' : '관리자만'}). ⚙️ 관리 › 기능 켜기·끄기에서 &apos;모두 사용&apos;으로 바꾼 뒤 안내를 보내 주세요.
        </MessageBar>
      )}
      {!p.orig && !ctx.thisYear && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 10 } }}>
          {ctx.year}학년도 연수로 등록합니다. 연수증 폴더는 &apos;{ctx.year}학년도&apos; 아래에 만들어지고, 번호도 {ctx.year}학년도 안에서 1번부터 붙습니다.
          {ctx.today < `${ctx.year}-03-01` && ' 대상 선생님은 지금 명단으로 정해지니, 3월에 명단이 바뀌면 연수를 열어 대상과 독촉을 다시 확인해 주세요.'}
        </MessageBar>
      )}
      {noList && (
        <MessageBar messageBarType={ctx.teachersErr ? MessageBarType.error : MessageBarType.info} isMultiline styles={{ root: { marginBottom: 10 } }}>
          {ctx.teachersErr ? `선생님 명단을 읽지 못했습니다(${ctx.teachersErr}). 명단이 있어야 대상·안내·독촉이 맞게 됩니다. ` : '선생님 명단을 읽는 중입니다. 잠시 기다려 주세요. '}
          {ctx.teachersErr && (
            <button type="button" className={styles.linkBtn} onClick={ctx.reloadTeachers}>
              다시 시도
            </button>
          )}
        </MessageBar>
      )}
      <div className={styles.trForm}>
        <div>
          <div className={styles.trLabel}>부서 *</div>
          <div className={styles.trChoice} role="radiogroup" aria-label="부서">
            {p.depts.map((d) => (
              <button
                key={d.id}
                type="button"
                role="radio"
                aria-checked={deptId === d.id}
                disabled={busy || !!orig}
                className={`${styles.trChoiceBtn} ${deptId === d.id ? styles.trChoiceOn : ''}`}
                onClick={() => setDeptId(d.id)}
              >
                {d.name}
              </button>
            ))}
          </div>
          {orig ? (
            <div className={styles.muted}>부서는 등록한 뒤에 바꿀 수 없습니다(연수증 폴더가 부서 아래에 있어서).</div>
          ) : (
            deptId && (
              <div className={styles.muted}>
                번호는 자동으로 붙습니다(다음:{' '}
                {nextNo(
                  ctx.list.filter((x) => x.t.year === ctx.year).map((x) => x.t),
                  deptId
                )}
                번).
              </div>
            )
          )}
        </div>
        <TextField
          label="연수 제목 *"
          placeholder="예: 교원 성인지 감수성 연수"
          value={title}
          maxLength={TITLE_MAX}
          onChange={(_, v) => setTitle(v || '')}
          disabled={busy}
          description={orig && title.trim() !== orig.title ? '저장하면 연수증 폴더와 이미 낸 파일 이름도 새 제목으로 바뀝니다.' : undefined}
        />
        <div>
          <div className={styles.trLabel}>구분 *</div>
          <div className={styles.trChoice} role="radiogroup" aria-label="필수 또는 선택">
            <button type="button" role="radio" aria-checked={required} disabled={busy} className={`${styles.trChoiceBtn} ${required ? styles.trChoiceOn : ''}`} onClick={() => {
                setRequired(true);
                if (!orig) setRemind(true);
              }}>
              필수 연수
            </button>
            <button type="button" role="radio" aria-checked={!required} disabled={busy} className={`${styles.trChoiceBtn} ${!required ? styles.trChoiceOn : ''}`} onClick={() => {
                setRequired(false);
                // 선택 연수는 독촉을 기본으로 걸지 않는다(듣지 않아도 되는 연수)
                if (!orig) setRemind(false);
              }}>
              선택 연수
            </button>
          </div>
        </div>
        <div className={styles.trDates}>
          <label>
            <span className={styles.trLabel}>시작일(선택)</span>
            <input
              type="date"
              value={start}
              disabled={busy}
              onChange={(e) => {
                // 시작일을 마감일보다 뒤로 바꾸면 마감일도 시작일로(10회차)
                const v = e.target.value;
                setStart(v);
                setEnd((x) => fitEnd(v, x));
              }}
            />
          </label>
          <span className={styles.trDateSep} aria-hidden>
            ~
          </span>
          <label>
            <span className={styles.trLabel}>제출 마감일 *</span>
            <input type="date" value={end} min={start || undefined} disabled={busy} onChange={(e) => setEnd(e.target.value)} onBlur={() => setEnd((x) => fitEnd(start, x))} />
            <span className={styles.muted}>이날까지 연수증을 받습니다. 지나도 낼 수 있고 &apos;늦게&apos;로 표시됩니다.</span>
          </label>
        </div>
        {end && end < ctx.today && <p className={styles.circWarn}>마감일이 이미 지났습니다.</p>}
        {end && endOutsideYear(end, tYear) && (
          <p className={styles.circWarn}>
            마감일이 {tYear}학년도({tYear}년 3월 ~ {tYear + 1}년 2월) 밖입니다.
            {orig ? ' 이 연수의 학년도는 바뀌지 않으니 마감일을 다시 확인해 주세요.' : ' 다른 학년도 연수라면 이 창을 닫고 맨 위에서 학년도를 바꾼 뒤 등록해 주세요.'}
          </p>
        )}
        <TextField label="설명(선택)" multiline rows={3} autoAdjustHeight value={desc} maxLength={1000} onChange={(_, v) => setDesc(v || '')} disabled={busy} placeholder="연수 듣는 방법, 이수 시간 등" />
        <TextField label="연수 주소(선택)" value={link} onChange={(_, v) => setLink(v || '')} disabled={busy} placeholder="https://…" />
        <div>
          <div className={styles.trLabel}>공문·안내 첨부(선택)</div>
          <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => input.current?.click()}>
            📎 파일 고르기
          </button>
          <input
            ref={input}
            type="file"
            multiple
            hidden
            onChange={(e) => {
              const l = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
              e.target.value = '';
              setFiles((f) => f.concat(l));
            }}
          />
          {(orig && orig.files && orig.files.length > 0) || files.length > 0 ? (
            <div className={styles.fileChips}>
              {((orig && orig.files) || []).map((f) => (
                <span key={f.url} className={styles.selChip}>
                  📎 {f.name}
                </span>
              ))}
              {files.map((f) => (
                <span key={`${f.name}|${f.size}`} className={styles.selChip}>
                  📄 {f.name}
                  <button type="button" onClick={() => setFiles(files.filter((x) => x !== f))} aria-label={`${f.name} 빼기`}>
                    ✕
                  </button>
                </span>
              ))}
            </div>
          ) : undefined}
        </div>
        <div>
          <div className={styles.trLabel}>누가 들어야 하나요? *</div>
          <div className={styles.trChoice} role="radiogroup" aria-label="대상">
            <button type="button" role="radio" aria-checked={target === 'all'} disabled={busy} className={`${styles.trChoiceBtn} ${target === 'all' ? styles.trChoiceOn : ''}`} onClick={() => setTarget('all')}>
              모든 선생님{teachers.length ? ` (${teachers.length}명)` : ''}
            </button>
            <button type="button" role="radio" aria-checked={target === 'pick'} disabled={busy} className={`${styles.trChoiceBtn} ${target === 'pick' ? styles.trChoiceOn : ''}`} onClick={() => setTarget('pick')}>
              고른 선생님{target === 'pick' ? ` (${people.length}명)` : ''}
            </button>
          </div>
          {target === 'pick' &&
            (ctx.teachers ? (
              <div style={{ marginTop: 8 }}>
                <RecipientPicker
                  teachers={teachers}
                  homerooms={ctx.data.homerooms}
                  myId=""
                  selected={picked}
                  onChange={setPicked}
                  busy={busy}
                  saved={groups.saved}
                  onRemoveSaved={groups.remove}
                  showSubjects
                  subjects={subjects}
                  deptGroups={ctx.settings.deptGroups}
                />
              </div>
            ) : (
              <Spinner size={SpinnerSize.small} label="선생님 목록을 불러오는 중..." />
            ))}
        </div>
        <div className={styles.trChecks}>
          <div className={styles.trLabel}>알림</div>
          <Checkbox
            label={orig ? '저장한 뒤 대상 선생님께 안내 채팅 다시 보내기' : '저장한 뒤 대상 선생님께 안내 채팅 보내기'}
            checked={notify}
            disabled={busy || noList}
            onChange={(_, c) => setNotify(!!c)}
          />
          <Checkbox
            label={days.length ? `예약 독촉: ${days.map(dueLabel).join(', ')} 아침에 그때까지 안 낸 분께 자동으로 알리기` : '예약 독촉(마감 3일 전·1일 전 아침)'}
            checked={remind && days.length > 0}
            disabled={busy || !days.length}
            onChange={(_, c) => setRemind(!!c)}
          />
          {!end && <span className={styles.muted}>마감일을 고르면 예약 독촉을 걸 수 있습니다.</span>}
          {!days.length && end && <span className={styles.muted}>마감이 너무 가까워 예약 독촉을 걸 날이 없습니다(내일부터 걸 수 있음).</span>}
        </div>
      </div>
      {step && <ProgressIndicator label={step.text} percentComplete={step.pct} />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
          {err}
        </MessageBar>
      )}
      {done && <MessageBar messageBarType={MessageBarType.success}>{done}</MessageBar>}
      {problem && (title || end) && <p className={styles.circWarn}>{problem}</p>}
      <div className={styles.composeSend}>
        <PrimaryButton text={busy ? '저장하는 중...' : orig ? '저장' : '등록하기'} disabled={busy || !!problem || (noList && target === 'all')} onClick={save} />
        <DefaultButton text="닫기" disabled={busy} onClick={close} />
      </div>
      {closeEl}
    </Sheet>
  );
}

