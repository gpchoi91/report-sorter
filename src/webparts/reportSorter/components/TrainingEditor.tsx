import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';

import { friendlyError } from '../services/graph';

import { ITeacher, loadSavedGroups } from '../services/teachers';

import { audit } from '../services/audit';

import { dueLabel } from '../services/circular';

import { ITrainDept, ITrainPerson, ITrainState, ITraining, TITLE_MAX, checkTraining, isGone, isTarget, needsAction, newTrainingId, nextNo, remindDays, statusOf, trainingHtml } from '../services/training';

import { RecipientPicker } from './RecipientPicker';

import { Sheet } from './Sheet';

import { ICtx, IRow, lower, userIdOf, rowsFor } from './TrainingParts';

// ---------------------------------------------------------------- 연수 등록·고치기

export function TrainingEditor(p: { ctx: ICtx; depts: ITrainDept[]; dept: string; orig?: ITraining; onClose: () => void; onSaved: (s: ITrainState, text: string) => void }): React.ReactElement {
  const { ctx, orig } = p;
  const [deptId, setDeptId] = React.useState(orig ? orig.deptId : p.dept);
  const [title, setTitle] = React.useState(orig ? orig.title : '');
  const [required, setRequired] = React.useState(orig ? orig.required : true);
  const [start, setStart] = React.useState(orig ? orig.start || '' : ctx.today);
  const [end, setEnd] = React.useState(orig ? orig.end : '');
  const [desc, setDesc] = React.useState(orig ? orig.desc || '' : '');
  const [link, setLink] = React.useState(orig ? orig.link || '' : '');
  const [target, setTarget] = React.useState<'all' | 'pick'>(orig ? orig.target : 'all');
  const [picked, setPicked] = React.useState<string[]>(() => (orig && orig.people ? orig.people.map((x) => x.id) : []));
  const [files, setFiles] = React.useState<File[]>([]);
  const [notify, setNotify] = React.useState(!orig);
  const [remind, setRemind] = React.useState(orig ? !!(orig.remindDates && orig.remindDates.length) : true);
  const [busy, setBusy] = React.useState(false);
  const [step, setStep] = React.useState<{ text: string; pct?: number } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [done, setDone] = React.useState<string | undefined>();
  const input = React.useRef<HTMLInputElement>(null);
  const saved = React.useMemo(() => loadSavedGroups(ctx.data.me.id), [ctx.data.me.id]);
  const teachers = ctx.teachers || [];
  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  // 고칠 때 명단에서 빠진 분도 대상에서 사라지지 않게 원래 사람을 이어 붙인다
  const origPeople: ITrainPerson[] = (orig && orig.people) || [];
  const people: ITrainPerson[] = picked
    .map((id) => (byId[id] ? { id, name: byId[id].name, email: lower(byId[id].email) } : origPeople.find((x) => x.id === id)))
    .filter((x): x is ITrainPerson => !!x);
  const dept = p.depts.find((d) => d.id === deptId);
  const draft = { deptId, title: title.trim(), end, start: start || undefined, target, people, link: link.trim() || undefined };
  const problem = checkTraining(draft, ctx.today);
  const days = remindDays(end, ctx.today);

  /** 대상 중 아직 낼 일이 있는 분(채팅·예약에 씀) */
  const audience = (s: ITrainState): IRow[] =>
    rowsFor(ctx, s).filter((r) => isTarget(s.t, r.email, s.t.target === 'all' ? teachers.map((t) => t.email) : undefined) && lower(r.email) !== ctx.myEmail);

  const save = async (): Promise<void> => {
    if (problem || !dept) return;
    setBusy(true);
    setErr(undefined);
    const notes: string[] = [];
    try {
      let s: ITrainState;
      if (!orig) {
        const id = newTrainingId(ctx.myEmail);
        const t: ITraining = {
          id,
          year: ctx.year,
          deptId,
          deptName: dept.name,
          no: nextNo(
            ctx.list.map((x) => x.t),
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
        if (oldTitle !== s.t.title) {
          setStep({ text: '연수증 폴더·파일 이름 바꾸는 중...' });
          const f = await ctx.store.renameCerts(s.t, oldTitle);
          if (f) notes.push(`파일 ${f}개는 이름을 바꾸지 못했습니다(열려 있었을 수 있음).`);
        }
      }
      // 첨부
      if (files.length) {
        const up: { name: string; url: string; size: number }[] = [];
        for (let i = 0; i < files.length; i++) {
          setStep({ text: `첨부 올리는 중 (${i + 1}/${files.length}) ${files[i].name}` });
          up.push(await ctx.store.uploadAttachment(s.t, files[i].name, await files[i].arrayBuffer()));
        }
        // eslint-disable-next-line require-atomic-updates
        s = await ctx.store.patch(s.t, (l) => ({ ...l, files: (l.files || []).concat(up) }));
      }
      ctx.update(s);
      // 예약 독촉: 예전 것은 지우고, 켜져 있으면 다시 건다(그때까지 안 낸 분만 받게 내면 지운다)
      const oldDays = (orig && orig.remindDates) || [];
      if (oldDays.some((d) => d >= ctx.today)) {
        setStep({ text: '예전 예약 독촉 지우는 중...' });
        await ctx.reminders.clear(s.t.id, oldDays.filter((d) => d >= ctx.today)).catch(() => notes.push('예전 예약 독촉을 다 지우지 못했습니다.'));
      }
      let reserved = 0;
      if (remind && days.length) {
        const who = audience(s).filter((r) => needsAction(statusOf(s, r.email)));
        let n = 0;
        const total = who.length * days.length;
        for (const r of who)
          for (const d of days) {
            setStep({ text: `예약 독촉 거는 중 (${++n}/${total})`, pct: n / total });
            try {
              await ctx.reminders.add({
                trainingId: s.t.id,
                email: r.email,
                date: d,
                name: r.name,
                sender: ctx.myEmail,
                html: trainingHtml({ t: s.t, kind: 'remind', name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(s.t.id) })
              });
              reserved++;
            } catch {
              /* 다음 */
            }
          }
        if (reserved < total) notes.push(`예약 독촉 ${total - reserved}건을 걸지 못했습니다.`);
      }
      const want = remind && reserved ? days : [];
      // eslint-disable-next-line require-atomic-updates
      if (JSON.stringify(want) !== JSON.stringify(s.t.remindDates || [])) s = await ctx.store.patch(s.t, (l) => ({ ...l, remindDates: want }));
      ctx.update(s);
      // 안내 채팅
      let sent = 0;
      const failed: string[] = [];
      if (notify) {
        const who = audience(s).filter((r) => statusOf(s, r.email) !== 'exempt');
        for (let i = 0; i < who.length; i++) {
          const r = who[i];
          setStep({ text: `안내 채팅 보내는 중 (${i + 1}/${who.length}) ${r.name} 선생님`, pct: (i + 1) / who.length });
          try {
            const uid = r.id || (await userIdOf(ctx, r));
            if (!uid) throw new Error('계정 없음');
            await ctx.graph.sendOneOnOne(ctx.data.me.id, uid, trainingHtml({ t: s.t, kind: 'notice', name: r.name, from: ctx.myName, appName: ctx.appName, link: ctx.link(s.t.id) }));
            sent++;
          } catch {
            failed.push(r.name);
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
      p.onSaved(s, text);
      p.onClose();
    } catch (e) {
      setErr(isGone(e) ? '그사이 다른 분이 이 연수를 지웠습니다.' : `저장하지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setStep(undefined);
      setBusy(false);
    }
  };

  return (
    <Sheet title={orig ? `✏️ ${orig.no}. ${orig.title} 고치기` : '＋ 연수 등록'} onClose={p.onClose} busy={busy} width={900}>
      <div className={styles.trForm}>
        <div>
          <div className={styles.trLabel}>부서</div>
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
          {orig && <div className={styles.muted}>부서는 등록한 뒤에 바꿀 수 없습니다(연수증 폴더가 부서 아래에 있어서).</div>}
        </div>
        <TextField
          label="연수 제목"
          required
          placeholder="예: 교원 성인지 감수성 연수"
          value={title}
          maxLength={TITLE_MAX}
          onChange={(_, v) => setTitle(v || '')}
          disabled={busy}
          description={orig && title.trim() !== orig.title ? '저장하면 연수증 폴더와 이미 낸 파일 이름도 새 제목으로 바뀝니다.' : undefined}
        />
        <div>
          <div className={styles.trLabel}>구분</div>
          <div className={styles.trChoice} role="radiogroup" aria-label="필수 또는 선택">
            <button type="button" role="radio" aria-checked={required} disabled={busy} className={`${styles.trChoiceBtn} ${required ? styles.trChoiceOn : ''}`} onClick={() => setRequired(true)}>
              필수 연수
            </button>
            <button type="button" role="radio" aria-checked={!required} disabled={busy} className={`${styles.trChoiceBtn} ${!required ? styles.trChoiceOn : ''}`} onClick={() => setRequired(false)}>
              선택 연수
            </button>
          </div>
        </div>
        <div className={styles.filterRow}>
          <span>기간</span>
          <span className={styles.ccDate}>
            <input type="date" value={start} disabled={busy} onChange={(e) => setStart(e.target.value)} aria-label="시작일" />
          </span>
          <span>~</span>
          <span className={styles.ccDate}>
            <input type="date" value={end} disabled={busy} onChange={(e) => setEnd(e.target.value)} aria-label="제출 마감일" />
          </span>
          <span className={styles.muted}>마감일까지 연수증을 받습니다</span>
        </div>
        {end && end < ctx.today && <p className={styles.circWarn}>마감일이 이미 지났습니다.</p>}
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
          <div className={styles.trLabel}>대상</div>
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
                <RecipientPicker teachers={teachers} homerooms={ctx.data.homerooms} myId="" selected={picked} onChange={setPicked} busy={busy} saved={saved} deptGroups={ctx.settings.deptGroups} />
              </div>
            ) : (
              <Spinner size={SpinnerSize.small} label="선생님 목록을 불러오는 중..." />
            ))}
        </div>
        <div className={styles.trChecks}>
          <Checkbox
            label={orig ? '저장한 뒤 대상 선생님께 안내 채팅 다시 보내기' : '저장한 뒤 대상 선생님께 안내 채팅 보내기'}
            checked={notify}
            disabled={busy}
            onChange={(_, c) => setNotify(!!c)}
          />
          <Checkbox
            label={days.length ? `예약 독촉: ${days.map(dueLabel).join(', ')} 아침에 그때까지 안 낸 분께 자동으로 알리기` : '예약 독촉(마감 3일 전·1일 전 아침)'}
            checked={remind && days.length > 0}
            disabled={busy || !days.length}
            onChange={(_, c) => setRemind(!!c)}
          />
          {!days.length && end && <span className={styles.muted}>마감이 너무 가까워 예약 독촉을 걸 날이 없습니다.</span>}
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
        <PrimaryButton text={busy ? '저장하는 중...' : orig ? '저장' : '등록하기'} disabled={busy || !!problem} onClick={save} />
        <DefaultButton text="닫기" disabled={busy} onClick={p.onClose} />
      </div>
    </Sheet>
  );
}

