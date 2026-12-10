import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppSettings, IPerson, saveSettingsAs } from '../services/config';
import { friendlyError } from '../services/graph';

import { featureLink } from '../services/enrollment';

import { audit } from '../services/audit';

import { DEPT_MAX, IManagerRequest, ITrainDept, addManager, autoApproveOn, deptList, deptManagers, deptNameTaken, newDeptId, requestResultHtml, withAutoApprove, withDept, withManagers } from '../services/training';

import { PersonPicker } from './PersonPicker';
import { Sheet } from './Sheet';

import { ICtx, lower, when, userIdOf, ReasonSheet } from './TrainingParts';

// ================================================================ 부서·담당자(관리자)

export function DeptTab({ ctx, focusReq }: { ctx: ICtx; focusReq?: string }): React.ReactElement {
  const depts = deptList(ctx.settings, true);
  const [reqs, setReqs] = React.useState<IManagerRequest[] | undefined>();
  const [name, setName] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [pick, setPick] = React.useState<ITrainDept | undefined>();
  const [rename, setRename] = React.useState<{ id: string; name: string } | undefined>();
  const [rejectOf, setRejectOf] = React.useState<IManagerRequest | undefined>();
  const auto = autoApproveOn(ctx.settings);
  const loadReqs = React.useCallback(() => {
    ctx.store
      .requests()
      .then(setReqs)
      .catch(() => setReqs([]));
  }, [ctx.store]);
  React.useEffect(loadReqs, [loadReqs]);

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
    const v = n.trim();
    if (!v) return;
    if (deptNameTaken(ctx.settings, v)) {
      setMsg({ ok: false, text: `'${v}' 부서가 이미 있습니다.` });
      return;
    }
    const d: ITrainDept = { id: newDeptId(ctx.settings), name: v.slice(0, DEPT_MAX) };
    if (await save(withDept(ctx.settings, d), '연수 부서 만듦')) {
      setName('');
      setMsg({ ok: true, text: `'${d.name}' 부서를 만들었습니다. 담당자를 정하거나, 선생님이 담당자 요청을 보내게 해 주세요.` });
    }
  };

  const decide = async (r: IManagerRequest, ok: boolean, reason?: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const latest = await ctx.store.readRequest(r.id);
      if (!latest || latest.state !== 'wait') {
        setMsg({ ok: false, text: '그사이 다른 관리자가 처리한 요청입니다.' });
        loadReqs();
        return;
      }
      if (ok) {
        const s = await saveSettingsAs(ctx.graph, ctx.data, addManager(ctx.settings, r.deptId, { name: r.by, email: r.byEmail }), 'training', ctx.myName);
        ctx.setSettings(s);
      }
      const done: IManagerRequest = { ...latest, state: ok ? 'ok' : 'no', doneBy: ctx.myName, doneAt: new Date().toISOString(), reason: reason || undefined };
      await ctx.store.saveRequest(done);
      let chat = '';
      try {
        const id = latest.byId || (await userIdOf(ctx, { name: r.by, email: r.byEmail }));
        if (!id) throw new Error('계정 없음');
        await ctx.graph.sendOneOnOne(ctx.data.me.id, id, requestResultHtml({ r: done, ok, appName: ctx.appName, link: featureLink(ctx.appLink, 'training') }));
      } catch {
        chat = ' 요청한 선생님께 채팅은 보내지 못했습니다.';
      }
      audit('training', ok ? '연수 담당자 허락' : '연수 담당자 거절', 1, `${r.deptName} ${r.by}`);
      setMsg({ ok: !chat, text: `${r.by} 선생님 ${r.deptName} 담당자 요청을 ${ok ? '허락' : '거절'}했습니다.${chat}` });
      loadReqs();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const waiting = (reqs || []).filter((r) => r.state === 'wait');
  const recent = (reqs || []).filter((r) => r.state !== 'wait').slice(0, 15);
  const suggest = (ctx.settings.deptGroups || []).map((g) => g.name).filter((n) => n && !deptNameTaken(ctx.settings, n));

  return (
    <div>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 10 } }}>
          {msg.text}
        </MessageBar>
      )}
      <h4 className={styles.mySetHead}>🙋 담당자 요청</h4>
      <Checkbox
        label="담당자 요청을 항상 허락(요청하면 바로 담당자가 되고 관리자에게는 알림만 감)"
        checked={auto}
        disabled={busy}
        onChange={(_, c) => save(withAutoApprove(ctx.settings, !!c), c ? '연수 담당자 항상 허락 켬' : '연수 담당자 항상 허락 끔').catch(() => undefined)}
      />
      {!reqs ? (
        <Spinner size={SpinnerSize.small} label="요청을 읽는 중..." />
      ) : waiting.length === 0 ? (
        <p className={styles.muted}>기다리는 요청이 없습니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>선생님</th>
                <th>부서</th>
                <th>한마디</th>
                <th>요청한 때</th>
                <th>처리</th>
              </tr>
            </thead>
            <tbody>
              {waiting.map((r) => (
                <tr key={r.id} className={r.id === focusReq ? styles.trFocus : undefined}>
                  <td className={styles.trNowrap}>{r.by}</td>
                  <td className={styles.trNowrap}>{r.deptName}</td>
                  <td>{r.note || ''}</td>
                  <td className={styles.trNowrap}>{when(r.at)}</td>
                  <td className={styles.trNowrap}>
                    <button type="button" className={styles.trMainBtn} disabled={busy} onClick={() => decide(r, true)}>
                      허락
                    </button>{' '}
                    <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setRejectOf(r)}>
                      거절
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {recent.length > 0 && (
        <details style={{ marginTop: 8 }} open={!!focusReq && recent.some((r) => r.id === focusReq)}>
          <summary className={styles.muted}>지난 요청 {recent.length}건</summary>
          <ul className={styles.resultList}>
            {recent.map((r) => (
              <li key={r.id} className={r.id === focusReq ? styles.trFocus : undefined}>
                {when(r.at)} {r.by} → {r.deptName}: {r.state === 'auto' ? '자동 허락' : r.state === 'ok' ? `허락(${r.doneBy})` : `거절(${r.doneBy}${r.reason ? `, ${r.reason}` : ''})`}
              </li>
            ))}
          </ul>
        </details>
      )}

      <h4 className={styles.mySetHead}>🗂️ 부서와 담당자</h4>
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
                <th />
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
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setPick(d)}>
                        👥 담당자
                      </button>{' '}
                      <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => setRename({ id: d.id, name: d.name })}>
                        ✏️ 이름
                      </button>{' '}
                      <button
                        type="button"
                        className={styles.pillBtn}
                        disabled={busy}
                        onClick={() => save(withDept(ctx.settings, { ...d, hidden: !d.hidden }), d.hidden ? '연수 부서 다시 보임' : '연수 부서 숨김').catch(() => undefined)}
                      >
                        {d.hidden ? '다시 보이기' : '숨기기'}
                      </button>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.muted}>부서를 지우는 대신 숨기면 예전 연수와 연수증은 그대로 남습니다. 부서 이름을 바꿔도 이미 만든 SharePoint 폴더 이름은 그대로입니다.</p>
      {pick && (
        <PersonPicker
          graph={ctx.graph}
          data={ctx.data}
          config={ctx.config}
          title={`${pick.name} 연수 담당자`}
          subText="담당자는 이 부서 연수를 등록하고 제출 현황을 확인합니다. 여러 명을 넣을 수 있습니다."
          initial={deptManagers(ctx.settings, pick.id)}
          notifyLabel="새로 들어온 선생님께 채팅으로 알리기"
          onSave={async (l: IPerson[], notify: boolean) => {
            const before = deptManagers(ctx.settings, pick.id);
            const s = await saveSettingsAs(ctx.graph, ctx.data, withManagers(ctx.settings, pick.id, l.map((p) => ({ name: p.name, email: lower(p.email) }))), 'training', ctx.myName);
            ctx.setSettings(s);
            audit('training', '연수 담당자 바꿈', l.length, pick.name);
            if (notify)
              for (const p of l.filter((x) => !before.some((b) => lower(b.email) === lower(x.email)))) {
                const id = await userIdOf(ctx, p).catch(() => undefined);
                if (id && id !== ctx.data.me.id)
                  await ctx.graph
                    .sendOneOnOne(
                      ctx.data.me.id,
                      id,
                      requestResultHtml({
                        r: { id: '', deptId: pick.id, deptName: pick.name, by: p.name, byEmail: p.email || '', byId: id, at: '', state: 'ok' },
                        ok: true,
                        appName: ctx.appName,
                        link: featureLink(ctx.appLink, 'training')
                      })
                    )
                    .catch(() => undefined);
              }
          }}
          onDismiss={() => setPick(undefined)}
        />
      )}
      {rename && (
        <Sheet title="부서 이름 바꾸기" onClose={() => setRename(undefined)} width={420} busy={busy}>
          <TextField label="부서 이름" value={rename.name} maxLength={DEPT_MAX} onChange={(_, v) => setRename({ ...rename, name: v || '' })} autoFocus />
          <p className={styles.muted}>이미 만든 연수의 부서 이름과 SharePoint 폴더 이름은 그대로 둡니다.</p>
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
      {rejectOf && (
        <ReasonSheet
          title={`${rejectOf.by} 선생님 요청 거절`}
          label="까닭(선택, 채팅에 함께 갑니다)"
          okText="거절하고 알리기"
          onClose={() => setRejectOf(undefined)}
          onOk={(reason) => {
            const r = rejectOf;
            setRejectOf(undefined);
            decide(r, false, reason).catch(() => undefined);
          }}
        />
      )}
    </div>
  );
}

