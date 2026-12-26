import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, TextField } from '@fluentui/react';
import { safeUrl } from '../services/safeUrl';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { IAppSettings, saveSettingsAs } from '../services/config';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { DEPT_MAX, ITrainDept, deptFolderPaths, deptList, deptManagers, deptNameTaken, newDeptId, withDept, withManagers } from '../services/training';
import { Sheet } from './Sheet';
import { useConfirm } from './Confirm';
import { ManagerPicker } from './ManagerPicker';
import { ICtx } from './TrainingParts';
import { ExternalLink } from './ExternalLink';

// ================================================================ 부서·담당자(관리자)

export function DeptTab({ ctx }: { ctx: ICtx }): React.ReactElement {
  const depts = deptList(ctx.settings, true);
  const [name, setName] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [pick, setPick] = React.useState<ITrainDept | undefined>();
  const [rename, setRename] = React.useState<{ id: string; name: string } | undefined>();
  const [confirm, confirmEl] = useConfirm();
  // 부서마다 연수증 폴더 열기 주소: undefined = 읽는 중, '' = 아직 폴더 없음(또는 읽지 못함)
  const [folders, setFolders] = React.useState<Record<string, string>>({});
  const folderKey = JSON.stringify(depts.map((d) => [d.id, deptFolderPaths(d, ctx.year, ctx.list.map((x) => x.t))]));
  React.useEffect(() => {
    let alive = true;
    const want = JSON.parse(folderKey) as [string, string[]][];
    setFolders({});
    Promise.all(
      want.map(async ([id, paths]) => {
        const url = await ctx.store.deptFolderUrl(paths).catch(() => undefined);
        if (alive) setFolders((f) => ({ ...f, [id]: url || '' }));
      })
    ).catch(() => undefined);
    return () => {
      alive = false;
    };
  }, [folderKey, ctx.store]);

  const save = async (next: IAppSettings, what: string): Promise<boolean> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const s = await saveSettingsAs(ctx.graph, ctx.data, next, 'training', ctx.myName);
      ctx.setSettings(s);
      audit('training', what, 1);
      return true;
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      return false;
    } finally {
      setBusy(false);
    }
  };

  const addDept = async (n: string): Promise<void> => {
    const v = n.trim().slice(0, DEPT_MAX);
    if (!v) return;
    if (deptNameTaken(ctx.settings, v)) {
      setMsg({ ok: false, text: `'${v}' 부서가 이미 있습니다.` });
      return;
    }
    const d: ITrainDept = { id: newDeptId(ctx.settings), name: v };
    if (await save(withDept(ctx.settings, d), '연수 부서 만듦')) {
      setName('');
      setMsg({ ok: true, text: `'${d.name}' 부서를 만들었습니다. 👥 담당자 지정으로 담당자를 정해 주세요(⚙️ 관리 › 담당자·권한에서도 바꿀 수 있습니다).` });
    }
  };

  const toggleHide = async (d: ITrainDept): Promise<void> => {
    if (!d.hidden) {
      const open = ctx.list.filter((s) => s.t.deptId === d.id && !s.t.closed).length;
      if (
        open &&
        !(await confirm(
          `${d.name}에 아직 마감하지 않은 연수가 ${open}개 있습니다.\n• 숨겨도 선생님은 그 연수에 연수증을 낼 수 있습니다.\n• 새 연수는 등록할 수 없습니다.\n• 담당자와 관리자는 연수 관리에서 계속 볼 수 있습니다.`,
          '그래도 숨기기'
        ))
      )
        return;
    }
    await save(withDept(ctx.settings, { ...d, hidden: !d.hidden }), d.hidden ? '연수 부서 다시 보임' : '연수 부서 숨김');
  };

  const suggest = (ctx.settings.deptGroups || []).map((g) => g.name).filter((n) => n && !deptNameTaken(ctx.settings, n));

  return (
    <div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 10 } }}>
          {msg.text}
        </MessageBar>
      )}
      <h4 className={`${styles.mySetHead} ${styles.trSectionHead}`}>🗂️ 부서 목록</h4>
      <div className={styles.filterRow}>
        <TextField placeholder="새 부서 이름(예: 연구부)" value={name} maxLength={DEPT_MAX} onChange={(_, v) => setName(v || '')} disabled={busy} onKeyDown={(e) => e.key === 'Enter' && addDept(name)} />
        <PrimaryButton text="＋ 부서 만들기" disabled={busy || !name.trim()} onClick={() => addDept(name)} />
      </div>
      {suggest.length > 0 && (
        <div className={styles.trSuggest}>
          <span className={styles.muted}>교과·부서 묶음에서 가져오기:</span>
          {suggest.map((n) => (
            <button key={n} type="button" className={styles.pillBtn} disabled={busy} onClick={() => addDept(n)}>
              ＋ {n}
            </button>
          ))}
        </div>
      )}
      {depts.length === 0 ? (
        <p className={styles.muted}>아직 부서가 없습니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>부서</th>
                <th>담당자</th>
                <th>연수</th>
                <th>연수증 폴더</th>
                <th>바꾸기</th>
              </tr>
            </thead>
            <tbody>
              {depts.map((d) => {
                const m = deptManagers(ctx.settings, d.id);
                const n = ctx.list.filter((s) => s.t.deptId === d.id).length;
                return (
                  <tr key={d.id} className={d.hidden ? styles.trHiddenRow : undefined}>
                    <td className={styles.trNowrap}>
                      <b>{d.name}</b>
                      {d.hidden && <span className={styles.trTag}>숨김</span>}
                    </td>
                    <td>{m.length ? m.map((p) => p.name).join(', ') : <span className={styles.muted}>없음</span>}</td>
                    <td className={styles.trNowrap}>{n}개</td>
                    <td className={styles.trNowrap}>
                      {folders[d.id] === undefined ? (
                        <span className={styles.muted}>확인 중…</span>
                      ) : safeUrl(folders[d.id]) ? (
                        <ExternalLink className={styles.pillBtn} href={safeUrl(folders[d.id]) || ''} title={`${ctx.year}학년도 ${d.name} 연수증 폴더(SharePoint) 열기`}>
                          📂 폴더 열기
                        </ExternalLink>
                      ) : (
                        <span className={styles.muted} title="이 부서로 연수를 등록하면 폴더가 생깁니다">아직 없음</span>
                      )}
                    </td>
                    <td>
                      <div className={styles.trBtnRow}>
                        <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setPick(d)}>
                          👥 담당자 지정
                        </button>
                        <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setRename({ id: d.id, name: d.name })}>
                          ✏️ 이름 변경
                        </button>
                        <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => toggleHide(d)}>
                          {d.hidden ? '👁️ 다시 보이기' : '🙈 숨기기'}
                        </button>
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.muted}>📂 폴더 열기는 고른 학년도의 부서 연수증 폴더(SharePoint)를 엽니다. 폴더는 그 부서로 연수를 처음 등록할 때 생깁니다. 부서를 지우는 대신 숨기면 예전 연수와 연수증은 그대로 남습니다. 부서 이름을 바꾸면 화면에는 새 이름이 보이지만, 이미 만든 SharePoint 폴더 이름은 그대로입니다.</p>
      {pick && (
        <ManagerPicker
          graph={ctx.graph}
          data={{ ...ctx.data, settings: ctx.settings }}
          config={ctx.config}
          appName={ctx.appName}
          appLink={ctx.appLink}
          settingsKey={`training.managers.${pick.id}`}
          role={`${pick.name} 연수 담당자`}
          current={deptManagers(ctx.settings, pick.id)}
          apply={(s, l) => withManagers(s, pick.id, l)}
          onSettings={ctx.setSettings}
          onNotified={(r) => setMsg({ ok: !r.failed.length, text: `새로 들어온 ${r.sent}명께 채팅으로 알렸습니다.${r.failed.length ? ` (못 보냄: ${r.failed.join(', ')})` : ''}` })}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {rename && (
        <Sheet title="부서 이름 바꾸기" onClose={() => setRename(undefined)} width={420} busy={busy}>
          <TextField label="부서 이름" value={rename.name} maxLength={DEPT_MAX} disabled={busy} onChange={(_, v) => setRename({ ...rename, name: v || '' })} autoFocus />
          <p className={styles.muted}>이미 만든 SharePoint 폴더 이름은 그대로 둡니다.</p>
          <div className={styles.composeSend}>
            <PrimaryButton
              text="저장"
              disabled={busy || !rename.name.trim() || deptNameTaken(ctx.settings, rename.name, rename.id)}
              onClick={async () => {
                const d = depts.find((x) => x.id === rename.id);
                if (d && (await save(withDept(ctx.settings, { ...d, name: rename.name.trim() }), '연수 부서 이름 바꿈'))) setRename(undefined);
              }}
            />
            <DefaultButton text="닫기" disabled={busy} onClick={() => setRename(undefined)} />
          </div>
          {deptNameTaken(ctx.settings, rename.name, rename.id) && <p className={styles.circWarn}>같은 이름의 부서가 이미 있습니다.</p>}
        </Sheet>
      )}
      {confirmEl}
    </div>
  );
}
