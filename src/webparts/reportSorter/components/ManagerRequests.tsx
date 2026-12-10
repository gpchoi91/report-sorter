import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField, Toggle } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, isAdmin, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { shortName } from '../services/classify';
import { audit } from '../services/audit';
import {
  GROUP_NAME,
  GROUPS,
  IManagerRequest,
  IReqDeps,
  ManagerRequestStore,
  NOTE_MAX,
  ReqGroup,
  cancelRequest,
  decideRequest,
  hasRoleAny,
  managerRoles,
  myMails,
  pendingOf,
  quitRole,
  removeFromRole,
  requestAutoOn,
  roleUsable,
  sendRequest,
  withRequestAuto
} from '../services/managerRequest';
import { Sheet } from './Sheet';
import { useConfirm } from './Confirm';

/**
 * 담당자 요청(공통 화면).
 *  - RequestSheet: 선생님이 담당 역할을 골라 요청(바로 허락이면 바로 담당자)
 *  - RequestPanel: 관리자가 '바로 허락'을 켜고 끄고, 기다리는 요청을 허락·거절
 */

export interface IReqProps {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
  /** 이 기능 묶음만(없으면 모두) */
  groups?: ReqGroup[];
}

const lower = (s?: string): string => (s || '').trim().toLowerCase();
const p2 = (n: number): string => String(n).padStart(2, '0');
function when(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${p2(d.getHours())}:${p2(d.getMinutes())}`;
}

function useDeps(p: IReqProps): IReqDeps {
  const store = React.useMemo(() => new ManagerRequestStore(p.graph, p.data.settingsLoc), [p.graph, p.data.settingsLoc]);
  return {
    graph: p.graph,
    data: p.data,
    config: p.config,
    appName: p.appName,
    appLink: p.appLink,
    myName: shortName(p.data.me.displayName),
    myEmail: lower(p.data.me.mail || p.data.me.userPrincipalName),
    store
  };
}

function useRequests(store: ManagerRequestStore, mine?: string[]): [IManagerRequest[] | undefined, string | undefined, () => void] {
  const mineKey = (mine || []).join(',');
  const [list, setList] = React.useState<IManagerRequest[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const seq = React.useRef(0);
  const load = React.useCallback(() => {
    const n = ++seq.current;
    setErr(undefined);
    store
      .listFull(mineKey ? mineKey.split(',') : undefined)
      .then((l) => {
        if (n !== seq.current) return;
        setList(l.items);
        if (l.failed) setErr(`요청 ${l.failed}건을 읽지 못했습니다. 잠시 뒤 다시 열어 주세요.`);
      })
      .catch((e) => {
        if (n !== seq.current) return;
        setErr(friendlyError(e));
        setList([]);
      });
  }, [store, mineKey]);
  React.useEffect(load, [load]);
  return [list, err, load];
}

/** 요청한 분: 이름(계정 앞부분) — 같은 이름 선생님을 가리게 */
const who = (r: IManagerRequest): string => `${r.by}(${r.byEmail.split('@')[0]})`;

/** 받침에 따라 조사 고르기(한글이 아니면 뒤의 것) */
function josa(word: string, withBatchim: string, without: string): string {
  const c = word.trim().charCodeAt(word.trim().length - 1);
  if (c >= 0xac00 && c <= 0xd7a3) return (c - 0xac00) % 28 ? withBatchim : without;
  return without;
}

const STATE_TEXT: Record<IManagerRequest['state'], string> = { wait: '기다리는 중', ok: '허락', no: '거절', auto: '바로 허락', cancel: '거둠' };

// ================================================================ 선생님: 담당자 요청 보내기

export function RequestSheet(p: IReqProps & { onClose: () => void }): React.ReactElement {
  const d = useDeps(p);
  const mails = myMails(d);
  const [list, err, reload] = useRequests(d.store, mails);
  const [ask, confirmEl] = useConfirm();
  const [pick, setPick] = React.useState<string | undefined>();
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const groups = p.groups || GROUPS;
  const roles = managerRoles(p.config, p.data.settings).filter((r) => groups.indexOf(r.group) >= 0);
  const cur = roles.find((r) => r.key === pick);
  const mine = (list || []).filter((r) => mails.indexOf(lower(r.byEmail)) >= 0).slice(0, 5);
  // 관리자가 뺀 적이 있는 담당은 바로 허락하지 않는다(보내기와 같은 판정)
  const auto = cur ? requestAutoOn(p.data.settings, cur.group) && !(list || []).some((x) => x.role === cur.key && !!x.removed) : true;

  const send = async (): Promise<void> => {
    if (!cur) return;
    if (auto && !(await ask(`요청하면 바로 '${cur.short}'${josa(cur.short, '이', '가')} 됩니다.\n• ${cur.desc}\n• 관리자에게는 알림이 갑니다.`, `${cur.short} 맡기`))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const r = await sendRequest(d, cur.key, note);
      if (r.settings) p.onSettings(r.settings);
      // 한 분에게도 못 보냈으면(채팅 실패·알릴 관리자 없음) 직접 말씀하시게 안내
      const chat = !r.sent ? ' 관리자에게 채팅은 보내지 못했습니다. 관리자에게 직접 말씀해 주세요.' : '';
      const rec = r.recordFailed ? ' 요청 기록은 남기지 못했습니다.' : '';
      setMsg({
        ok: !chat && !rec,
        text:
          r.r.state === 'auto'
            ? `${cur.name}가 되었습니다.${r.sent ? ' 관리자에게는 알림이 갔습니다.' : ''}${chat}${rec}`
            : `${cur.name} 요청을 보냈습니다. 관리자가 허락하면 채팅으로 알려 드립니다.${chat}`
      });
      setPick(undefined);
      setNote('');
      reload();
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
      reload();
    } finally {
      setBusy(false);
    }
  };

  const quit = async (r: (typeof roles)[number]): Promise<void> => {
    if (!(await ask(`'${r.short}'${josa(r.short, '을', '를')} 그만두시겠습니까?\n• 담당자 목록에서 빠지고 관리자에게 알림이 갑니다.`, '담당 그만두기'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      p.onSettings(await quitRole(d, r.key));
      setMsg({ ok: true, text: `${r.short}에서 빠졌습니다. 관리자에게 알림이 갔습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const cancel = async (id: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      await cancelRequest(d, id);
      setMsg({ ok: true, text: '요청을 거뒀습니다.' });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
      reload();
    }
  };

  return (
    <Sheet title="🙋 담당자 요청" onClose={p.onClose} width={560} busy={busy}>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        이 앱에서 업무를 맡아 관리하는 담당자가 되려면 고르고 요청하세요. 관리자에게 알림이 갑니다.
      </p>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {err && <MessageBar messageBarType={MessageBarType.warning}>지난 요청을 읽지 못했습니다: {err}</MessageBar>}
      {!d.myEmail && <MessageBar messageBarType={MessageBarType.warning}>계정 이메일을 알 수 없어 담당자 요청을 할 수 없습니다. 관리자에게 직접 말씀해 주세요.</MessageBar>}
      {!list ? (
        <Spinner size={SpinnerSize.small} label="불러오는 중..." />
      ) : (
        groups.map((g) => {
          const rs = roles.filter((r) => r.group === g);
          if (!rs.length) return null;
          return (
            <div key={g} className={styles.reqGroup}>
              <div className={styles.trLabel}>{GROUP_NAME[g]}</div>
              <div className={styles.trChoice} role="radiogroup" aria-label={GROUP_NAME[g]}>
                {rs.map((r) => {
                  const have = hasRoleAny(r, mails);
                  const wait = !!pendingOf(list, r.key, d.myEmail);
                  const off = !roleUsable(r, p.data.settings);
                  return (
                    <button
                      key={r.key}
                      type="button"
                      role="radio"
                      aria-checked={pick === r.key}
                      title={r.desc}
                      className={`${styles.trChoiceBtn} ${pick === r.key ? styles.trChoiceOn : ''}`}
                      disabled={busy || have || wait || off || !d.myEmail}
                      onClick={() => setPick(r.key)}
                    >
                      {r.short}
                      {have ? ' · 맡는 중' : wait ? ' · 기다리는 중' : off ? ' · 준비 중' : ''}
                    </button>
                  );
                })}
              </div>
              {rs
                .filter((r) => hasRoleAny(r, mails))
                .map((r) => (
                  <p key={r.key} className={styles.muted} style={{ margin: '4px 0' }}>
                    {r.short}
                    {josa(r.short, '을', '를')} 맡고 계십니다.{' '}
                    <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => quit(r)}>
                      담당 그만두기
                    </button>
                  </p>
                ))}
            </div>
          );
        })
      )}
      {roles.length === 0 && <p className={styles.muted}>요청할 수 있는 담당이 없습니다(연수 담당은 관리자가 부서를 먼저 만들어야 합니다). 관리자에게 문의해 주세요.</p>}
      {cur && (
        <>
          <p className={styles.trWarnText}>{cur.desc}</p>
          <TextField label="한마디(선택)" placeholder="예: 올해 연구부 연수 담당을 맡았습니다" value={note} maxLength={NOTE_MAX} onChange={(_, v) => setNote(v || '')} disabled={busy} />
          <p className={styles.muted}>{auto ? '요청하면 바로 담당자가 되고, 관리자에게는 알림이 갑니다.' : '관리자가 허락하면 담당자가 되고, 채팅으로 알려 드립니다.'}</p>
        </>
      )}
      <div className={styles.composeSend}>
        <PrimaryButton text={busy ? '보내는 중...' : cur ? (auto ? `${cur.short} 맡기` : `${cur.short} 요청 보내기`) : '요청할 업무를 고르세요'} disabled={busy || !cur} onClick={send} />
        <DefaultButton text="닫기" disabled={busy} onClick={p.onClose} />
      </div>
      {mine.length > 0 && (
        <>
          <div className={styles.trLabel}>내가 보낸 요청</div>
          <ul className={styles.resultList}>
            {mine.map((r) => (
              <li key={r.id}>
                {when(r.at)} {r.roleName}: {STATE_TEXT[r.state]}
                {r.state === 'no' && r.reason ? ` (${r.reason})` : ''}{' '}
                {r.state === 'wait' && (
                  <button type="button" className={styles.pillBtn} disabled={busy} onClick={() => cancel(r.id)}>
                    요청 거두기
                  </button>
                )}
              </li>
            ))}
          </ul>
        </>
      )}
      {confirmEl}
    </Sheet>
  );
}

// ================================================================ 관리자: 바로 허락·허락·거절

export function RequestPanel(p: IReqProps & { focusReq?: string }): React.ReactElement {
  const d = useDeps(p);
  const [list, err, reload] = useRequests(d.store);
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [rejectOf, setRejectOf] = React.useState<IManagerRequest | undefined>();
  const [reason, setReason] = React.useState('');
  const groups = p.groups || GROUPS;
  const inGroups = (r: IManagerRequest): boolean => groups.indexOf(r.group) >= 0;
  const waiting = (list || []).filter((r) => r.state === 'wait' && inGroups(r));
  const done = (list || []).filter((r) => r.state !== 'wait' && inGroups(r));
  // 최근 20건 + 링크로 연 요청(20건 밖이어도 보이게)
  const recent = done.slice(0, 20).concat(done.slice(20).filter((r) => r.id === p.focusReq));
  const [ask, confirmEl] = useConfirm();
  const roles = managerRoles(p.config, p.data.settings);
  const roleNow = (key: string): (typeof roles)[number] | undefined => roles.find((x) => x.key === key);
  const weekAgo = Date.now() - 7 * 86400000;
  // 최근 7일 바로 허락으로 들어와 아직 담당 중인 분(잘못 들어왔으면 빼기)
  const autoIn = done.filter((r) => {
    if (r.state !== 'auto' || r.removed || new Date(r.at).getTime() < weekAgo) return false;
    const role = roleNow(r.role);
    return !!role && hasRoleAny(role, [lower(r.byEmail)]);
  });
  const amAdmin = isAdmin(p.config, p.data);

  const remove = async (r: IManagerRequest): Promise<void> => {
    const role = roleNow(r.role);
    if (!role) return;
    if (!(await ask(`${r.by} 선생님을 '${role.short}' 담당자에서 빼시겠습니까?\n• 선생님께 따로 알림은 가지 않습니다.\n• 이 선생님이 다시 요청하면 바로 허락하지 않고 관리자 허락을 기다립니다.`, '담당자에서 빼기'))) return;
    setBusy(true);
    setMsg(undefined);
    try {
      p.onSettings(await removeFromRole(d, r.role, r.byEmail, r.id));
      reload();
      setMsg({ ok: true, text: `${r.by} 선생님을 ${role.short} 담당자에서 뺐습니다.` });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const setAuto = async (g: ReqGroup, on: boolean): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const s = await saveSettingsAs(p.graph, p.data, withRequestAuto(p.data.settings, g, on), `requestAutoApprove.${g}`, d.myName);
      p.onSettings(s);
      audit('managerRequest', on ? '담당자 요청 바로 허락 켬' : '담당자 요청 바로 허락 끔', 1, GROUP_NAME[g]);
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
    }
  };

  const decide = async (r: IManagerRequest, ok: boolean, why?: string): Promise<void> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const res = await decideRequest(d, r.id, ok, why);
      if (res.settings) p.onSettings(res.settings);
      setMsg({
        ok: !res.chatFailed,
        text: `${r.by} 선생님 ${r.roleName} 요청을 ${ok ? '허락' : '거절'}했습니다.${res.chatFailed ? ' 요청한 선생님께 채팅은 보내지 못했습니다.' : ''}`
      });
    } catch (e) {
      setMsg({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(false);
      reload();
    }
  };

  return (
    <div className={styles.reqPanel}>
      <h4 className={styles.mySetHead}>🙋 담당자 요청</h4>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginBottom: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {groups.length > 1 && <div className={styles.trLabel}>담당자 요청 바로 허락</div>}
      <div className={styles.reqToggles}>
        {groups.map((g) => (
          <Toggle
            key={g}
            label={groups.length > 1 ? GROUP_NAME[g] : '담당자 요청 바로 허락'}
            inlineLabel
            onText="켜짐"
            offText="꺼짐"
            checked={requestAutoOn(p.data.settings, g)}
            disabled={busy || !amAdmin}
            onChange={(_, c) => setAuto(g, !!c)}
          />
        ))}
      </div>
      <p className={styles.muted}>켜면 선생님이 요청하자마자 담당자가 되고, 관리자에게는 알림만 갑니다. 끄면 관리자가 여기서 허락해야 담당자가 됩니다.{groups.indexOf('duty') >= 0 ? " 지도 당번의 '당번 바꾸기 자동 허락'과는 다른 설정입니다." : ''}</p>
      {autoIn.length > 0 && (
        <>
          <div className={styles.trLabel}>최근 7일 바로 허락으로 담당자가 된 분</div>
          <ul className={styles.resultList}>
            {autoIn.map((r) => (
              <li key={r.id} className={r.id === p.focusReq ? styles.trFocus : undefined}>
                {when(r.at)} {who(r)} → {roleNow(r.role)?.short || r.roleName}{' '}
                {amAdmin && (
                  <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => remove(r)}>
                    담당자에서 빼기
                  </button>
                )}
              </li>
            ))}
          </ul>
        </>
      )}
      <div className={styles.trLabel}>🕒 기다리는 요청 {list ? waiting.length : ''}</div>
      {err && <MessageBar messageBarType={MessageBarType.warning}>요청을 읽지 못했습니다: {err}</MessageBar>}
      {!list ? (
        <Spinner size={SpinnerSize.small} label="요청을 읽는 중..." />
      ) : waiting.length === 0 ? (
        <p className={styles.muted}>기다리는 요청이 없습니다. 요청이 오면 여기에 보이고 채팅으로도 알려 드립니다.</p>
      ) : (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>선생님</th>
                <th>담당</th>
                <th>한마디</th>
                <th>요청한 때</th>
                <th>처리</th>
              </tr>
            </thead>
            <tbody>
              {waiting.map((r) => (
                <tr key={r.id} className={r.id === p.focusReq ? styles.trFocus : undefined}>
                  <td className={styles.trNowrap}>{who(r)}</td>
                  <td>{roleNow(r.role)?.short || r.roleName}</td>
                  <td>{r.note || ''}</td>
                  <td className={styles.trNowrap}>{when(r.at)}</td>
                  <td>
                    <div className={styles.trBtnRow}>
                      <button type="button" className={styles.trMainBtn} disabled={busy || !amAdmin} onClick={() => decide(r, true)}>
                        허락
                      </button>
                      <button
                        type="button"
                        className={styles.pillBtn}
                        disabled={busy || !amAdmin}
                        onClick={() => {
                          setReason('');
                          setRejectOf(r);
                        }}
                      >
                        거절
                      </button>
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {recent.length > 0 && (
        <details style={{ marginTop: 8 }} open={!!p.focusReq && recent.some((r) => r.id === p.focusReq)}>
          <summary className={styles.muted}>지난 요청 {recent.length}건</summary>
          <ul className={styles.resultList}>
            {recent.map((r) => (
              <li key={r.id} className={r.id === p.focusReq ? styles.trFocus : undefined}>
                {when(r.at)} {who(r)} → {roleNow(r.role)?.short || r.roleName}: {STATE_TEXT[r.state]}
                {r.removed ? ' · 담당자에서 뺌' : ''}
                {r.state === 'ok' || r.state === 'no' ? `(${r.doneBy}${r.reason ? `, ${r.reason}` : ''})` : ''}
              </li>
            ))}
          </ul>
        </details>
      )}
      {!!p.focusReq && list && !(list || []).some((r) => r.id === p.focusReq) && <p className={styles.muted}>링크의 요청을 찾지 못했습니다. 지워졌을 수 있습니다.</p>}
      {rejectOf && (
        <Sheet title={`${rejectOf.by} 선생님 요청 거절`} onClose={() => setRejectOf(undefined)} width={480}>
          <TextField label="까닭(선택, 채팅에 함께 갑니다)" value={reason} maxLength={NOTE_MAX} onChange={(_, v) => setReason(v || '')} autoFocus />
          <div className={styles.composeSend}>
            <PrimaryButton
              text="거절하고 알리기"
              onClick={() => {
                const r = rejectOf;
                setRejectOf(undefined);
                decide(r, false, reason).catch(() => undefined);
              }}
            />
            <DefaultButton text="닫기" onClick={() => setRejectOf(undefined)} />
          </div>
        </Sheet>
      )}
      {confirmEl}
    </div>
  );
}
