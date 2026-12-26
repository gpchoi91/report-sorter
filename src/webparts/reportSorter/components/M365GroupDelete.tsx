import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, IComboBoxOption, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { useStay } from './useStay';
import { AppComboBox } from './Combo';
import { DetailText } from './ViewBoundary';
import { ConfirmRun, when } from './M365Parts';
import { ITabProps, ResultBox } from './M365CenterView';
import { NewGroupTab } from './M365Create';
import { MailRunBox } from './MailRun';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { DEFAULT_CONFIG, IAppData } from '../services/config';
import {
  DEL_KIND_TEXT,
  ICApplyResult,
  ICGroup,
  IDelGroupInfo,
  IDeletedGroup,
  deleteCenterGroup,
  deleteGroupCheck,
  psq,
  delGroupKind,
  dropGroupOp,
  ensureCenterScopes,
  loadDelGroupInfo,
  loadDeletedGroups,
  isPartialList,
  restoreDeletedGroup
} from '../services/m365Center';
import { classOfGroup } from '../services/studentAccounts';
import { IMailOp } from '../services/exoRunner';
import { ExternalLink } from './ExternalLink';

const isClass = (g: ICGroup): boolean => !!classOfGroup(g);
/** 앱 설정이 쓰는 그룹(선생님 명단 그룹)이면 그 쓰임 */
function appUseOf(app: IAppData | undefined): (g: ICGroup) => string | undefined {
  const mails: { [m: string]: string } = {};
  const add = (m: string | undefined, why: string): void => {
    const k = String(m || '').trim().toLowerCase();
    if (k && k.indexOf('@') > 0 && !mails[k]) mails[k] = why;
  };
  add(DEFAULT_CONFIG.teacherGroupMail, '선생님 명단');
  if (app && app.settings && app.settings.teacherSource) (app.settings.teacherSource.groups || []).forEach((x) => add(x.mail, '선생님 명단'));
  return (g) => mails[String(g.mail || '').trim().toLowerCase()];
}

/** 그룹 만들기/삭제 탭(1.97.3): 위에서 할 일을 고른다 */
export function GroupMakeDeleteTab(p: ITabProps): React.ReactElement {
  const [mode, setMode] = React.useState<'create' | 'delete'>('create');
  const [stay, stayEl] = useStay();
  const [busy, setBusy] = React.useState(false);
  return (
    <div>
      <ChoiceGroup
        label="할 일"
        selectedKey={mode}
        disabled={busy}
        options={[
          { key: 'create', text: '그룹 만들기' },
          { key: 'delete', text: '그룹 지우기' }
        ]}
        onChange={(_, o) => o && o.key !== mode && stay(() => setMode(o.key as 'create' | 'delete'))}
        styles={{ flexContainer: { display: 'flex', gap: 16, flexWrap: 'wrap' } }}
      />
      {stayEl}
      <div style={{ marginTop: 8 }}>
        {mode === 'create' ? (
          <NewGroupTab
            {...p}
            onBusy={(b) => {
              setBusy(b);
              p.onBusy(b);
            }}
          />
        ) : (
          <DeleteGroupTab
            {...p}
            onBusy={(b) => {
              setBusy(b);
              p.onBusy(b);
            }}
          />
        )}
      </div>
    </div>
  );
}

/**
 * 그룹 지우기(1.97.3, 사용자 요청). Microsoft 365 그룹·보안 그룹은 Graph로(기록·M365는 30일 안 되살리기),
 * 메일 그룹·메일 사용 보안 그룹은 Azure 실행기(runbook v6 drop)로(되살릴 수 없음). 지우기 전 이름을 다시 적어 확인.
 */
export function DeleteGroupTab(p: ITabProps): React.ReactElement {
  const { data } = p;
  const [gid, setGid] = React.useState<string | undefined>();
  const [info, setInfo] = React.useState<IDelGroupInfo | undefined>();
  const [infoBusy, setInfoBusy] = React.useState(false);
  const [ask, setAsk] = React.useState(false);
  const [typed, setTyped] = React.useState('');
  const [ack, setAck] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [note, setNote] = React.useState<string | undefined>();
  const [result, setResult] = React.useState<ICApplyResult | undefined>();
  /** 메일 그룹 지우기: 확인한 뒤 실행기 상자(고정) */
  const [mailRun, setMailRun] = React.useState<{ ops: IMailOp[]; name: string; mail: string } | undefined>();
  const [runBusy, setRunBusy] = React.useState(false);
  const [deleted, setDeleted] = React.useState<IDeletedGroup[] | undefined>();
  const [restoreAsk, setRestoreAsk] = React.useState<IDeletedGroup | undefined>();
  const [restoreMsg, setRestoreMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const lock = React.useRef(false);
  const reqN = React.useRef(0);
  React.useEffect(() => {
    p.onBusy(!!busy);
  }, [busy]);
  const g = gid ? data.groupMap[gid] : undefined;
  const appUse = React.useMemo(() => appUseOf(p.runner && p.runner.app), [p.runner]);
  const chk = gid ? deleteGroupCheck(g, info || {}, isClass, appUse) : undefined;
  const kind = g ? delGroupKind(g) : undefined;
  const locked = !!busy || runBusy || !!mailRun;

  const groupOptions: IComboBoxOption[] = React.useMemo(
    () =>
      data.groups
        .slice()
        .sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko'))
        .map((x) => ({ key: x.id, text: `${x.displayName}${x.mail ? ` (${x.mail})` : ''} · ${DEL_KIND_TEXT[delGroupKind(x)]}${x.description ? ` · ${x.description.slice(0, 60)}` : ''}` })),
    [data.groups]
  );

  const pickGroup = (id: string | undefined): void => {
    setGid(id);
    setInfo(undefined);
    setResult(undefined);
    setNote(undefined);
    const x = id ? data.groupMap[id] : undefined;
    if (!x) return;
    setInfoBusy(true);
    // 그룹을 빨리 바꿔 고르면 앞 그룹의 회원 수가 뒤에 오지 않게
    const n = ++reqN.current;
    loadDelGroupInfo(data.call, x)
      .then((r) => n === reqN.current && setInfo(r))
      .catch(() => n === reqN.current && setInfo({}))
      .finally(() => n === reqN.current && setInfoBusy(false));
  };

  const open = (): void => {
    setTyped('');
    setAck(false);
    setAsk(true);
  };

  const run = async (): Promise<void> => {
    if (!g || lock.current) return;
    setAsk(false);
    setNote(undefined);
    setResult(undefined);
    if (kind === 'mail') {
      setMailRun({ ops: [dropGroupOp(g, { name: data.me.name, mail: data.me.mail })], name: g.displayName, mail: g.mail || '' });
      return;
    }
    lock.current = true;
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('그룹을 지우는 중…');
      const r = await deleteCenterGroup(p.deps(), g, info || {}, { isClass, appUse });
      setResult(r);
      audit('m365', `관리센터 그룹 지우기${data.test ? '(테스트)' : ''}`, 1, g.displayName.slice(0, 40));
      if (!r.failed) {
        setGid(undefined);
        setInfo(undefined);
        setDeleted(undefined);
      }
      await p.onDone();
    } catch (e) {
      setNote(friendlyError(e));
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  const loadDel = async (): Promise<void> => {
    setRestoreMsg(undefined);
    try {
      setDeleted(await loadDeletedGroups(data.call));
    } catch (e) {
      setDeleted([]);
      setRestoreMsg({ ok: false, text: `지운 그룹 목록을 읽지 못했습니다. ${friendlyError(e)}` });
    }
  };

  const restore = async (x: IDeletedGroup): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setRestoreAsk(undefined);
    setRestoreMsg(undefined);
    try {
      setBusy('그룹을 되살리는 중…');
      if (data.test) {
        setRestoreMsg({ ok: true, text: `테스트 주소라 '${x.displayName}'을(를) 실제로 되살리지 않았습니다.` });
      } else {
        await ensureCenterScopes(data.call);
        await restoreDeletedGroup(data.call, x.id);
        audit('m365', '관리센터 그룹 되살리기', 1, x.displayName.slice(0, 40));
        setRestoreMsg({ ok: true, text: `'${x.displayName}'을(를) 되살렸습니다. 회원·팀·사이트가 돌아오기까지 몇 분~하루 걸릴 수 있습니다.` });
        setDeleted((prev) => (prev || []).filter((y) => y.id !== x.id));
        await p.onDone();
      }
    } catch (e) {
      setRestoreMsg({ ok: false, text: `되살리지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  const nameOk = !!g && typed.trim() === g.displayName.trim();
  const strong = chk ? chk.strong : [];

  return (
    <div>
      <div className={styles.muted} style={{ wordBreak: 'keep-all', marginBottom: 6 }}>
        지울 그룹을 고르면 종류·회원 수·연결된 팀과 사이트가 보입니다. Microsoft 365 그룹은 지운 뒤 30일 안에 되살릴 수 있고, 보안 그룹·메일 그룹(메일 사용 보안 그룹 포함)은 지우면 되살릴 수 없습니다. 메일 그룹은 Azure 실행기가 지우고, 그 결과는 관리 › 실행기 자동 작업의 실행 기록에 남습니다(여기 기록·되돌리기에는 Microsoft 365 그룹·보안 그룹만).
      </div>
      <div className={styles.mcPickRow}>
        <div style={{ flex: '1 1 320px', minWidth: 240 }}>
          <AppComboBox
            label="지울 그룹"
            allowFreeform
            autoComplete="on"
            openOnType
            placeholder="그룹 이름·메일로 찾기"
            options={groupOptions}
            selectedKey={gid || null}
            disabled={locked}
            onChange={(_, o) => pickGroup(o ? String(o.key) : undefined)}
          />
        </div>
      </div>
      {g && chk && (
        <div className={styles.mcTasks} style={{ marginTop: 8 }}>
          <div className={styles.mcTask} style={{ wordBreak: 'keep-all' }}>
            <div>
              <b>{g.displayName}</b> · {kind ? DEL_KIND_TEXT[kind] : ''}
              {g.mail ? <span className={styles.muted}> · {g.mail}</span> : null}
            </div>
            <div className={styles.muted} style={{ fontSize: 13, marginTop: 4 }}>
              {infoBusy ? (
                '회원 수·소유자를 읽는 중…'
              ) : (
                <>
                  회원 {info && info.members !== undefined ? `${info.members}명` : '(읽지 못함)'}
                  {info && info.owners && info.owners.length ? ` · 소유자 ${info.owners.join(', ')}` : ''}
                  {(g.assignedLicenses || []).length ? ` · 그룹 라이선스 ${(g.assignedLicenses || []).length}개` : ''}
                  {info && info.siteUrl ? (
                    <>
                      {' · '}
                      <ExternalLink href={info.siteUrl}>
                        SharePoint 사이트
                      </ExternalLink>
                    </>
                  ) : null}
                </>
              )}
            </div>
          </div>
        </div>
      )}
      {chk && chk.block && !mailRun && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 }, text: { wordBreak: 'keep-all' } }}>
          {chk.block}
        </MessageBar>
      )}
      {chk && !chk.block && strong.map((x, i) => (
        <MessageBar key={`s${i}`} messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {x}
        </MessageBar>
      ))}
      {chk && !chk.block && chk.warns.map((x, i) => (
        <MessageBar key={`w${i}`} messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {x}
        </MessageBar>
      ))}
      {g && chk && !chk.block && !mailRun && (
        <div style={{ marginTop: 10 }}>
          <PrimaryButton text={kind === 'mail' ? '메일 그룹 지우기…' : '그룹 지우기…'} disabled={locked || infoBusy || !data.canWrite} onClick={open} />
        </div>
      )}
      {mailRun &&
        (p.runner ? (
          <MailRunBox
            graph={p.runner.graph}
            app={p.runner.app}
            allowed={p.runner.allowed}
            ops={mailRun.ops}
            source="간편 관리센터"
            title={`메일 그룹 지우기: ${mailRun.name.slice(0, 80)}`}
            heading="메일 그룹 지우기"
            runText="앱에서 바로 지우기"
            confirmLines={[`'${mailRun.name}'(${mailRun.mail})을(를) 지웁니다. 되살릴 수 없습니다.`, '보통 1~3분 걸립니다.']}
            scriptTitle="메일 그룹 지우기(Exchange PowerShell)"
            script={`Connect-ExchangeOnline\r\nRemove-DistributionGroup -Identity ${psq(mailRun.mail)} -BypassSecurityGroupManagerCheck -Confirm:$false`}
            disabled={!data.canWrite}
            onBusy={(b) => {
              setRunBusy(b);
              p.onBusy(b);
            }}
            onDone={(rec) => {
              if ((rec.results || []).some((x) => x.r === 'ok')) audit('m365', '관리센터 메일 그룹 지우기', 1, rec.ops[0] ? String(rec.ops[0].gName || '').slice(0, 40) : '');
              p.onDone().catch(() => undefined);
            }}
          />
        ) : (
          <div className={styles.mcWarn} style={{ marginTop: 8 }}>
            Azure 실행기를 쓸 수 없어 Exchange PowerShell로 지워 주세요: Remove-DistributionGroup -Identity {psq(mailRun.mail)}
          </div>
        ))}
      {mailRun && !runBusy && (
        <div style={{ marginTop: 8, display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
          <DefaultButton
            text="다른 그룹 고르기"
            onClick={() => {
              setMailRun(undefined);
              setGid(undefined);
              setInfo(undefined);
            }}
          />
          <span style={{ fontSize: 12, color: 'var(--rs-muted)' }}>결과는 관리 › 실행기 자동 작업의 실행 기록에도 남습니다.</span>
        </div>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 8 }} />}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          <DetailText text={note} />
        </MessageBar>
      )}
      {result && <ResultBox r={result} />}

      <h4 className={styles.mySetHead}>지운 Microsoft 365 그룹 되살리기(30일 안)</h4>
      {deleted === undefined ? (
        <DefaultButton text="지운 그룹 보기" disabled={!!busy} onClick={() => loadDel().catch(() => undefined)} />
      ) : (
        <div>
          {restoreMsg && (
            <MessageBar messageBarType={restoreMsg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setRestoreMsg(undefined)} styles={{ root: { marginBottom: 6 } }}>
              {restoreMsg.text}
            </MessageBar>
          )}
          {isPartialList(deleted) && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 6 } }}>
              지운 그룹이 너무 많아 최근 것 일부만 읽었습니다. 찾는 그룹이 없으면 Microsoft 365 관리 센터 › 팀 및 그룹 › 삭제된 그룹에서 찾아 주세요.
            </MessageBar>
          )}
          {!deleted.length ? (
            <div className={styles.muted}>30일 안에 지운 Microsoft 365 그룹이 없습니다.</div>
          ) : (
            <div className={styles.tableWrap} style={{ maxHeight: 320, overflowY: 'auto' }}>
              <table className={styles.table}>
                <tbody>
                  {deleted.map((x) => (
                    <tr key={x.id}>
                      <td className={styles.mcName}>
                        {x.displayName}
                        <div className={styles.muted} style={{ fontSize: 12, overflowWrap: 'anywhere' }}>
                          {x.mail || ''}
                        </div>
                      </td>
                      <td style={{ whiteSpace: 'nowrap' }}>{x.deletedDateTime ? `${when(x.deletedDateTime)} 지움` : ''}</td>
                      <td>
                        <DefaultButton text="되살리기" disabled={!!busy || !data.canWrite} onClick={() => setRestoreAsk(x)} styles={{ root: { minWidth: 0, height: 28 } }} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
          <DefaultButton text="새로 고침" disabled={!!busy} onClick={() => loadDel().catch(() => undefined)} styles={{ root: { marginTop: 6 } }} />
        </div>
      )}

      {ask && g && chk && (
        <ConfirmRun
          title={`'${g.displayName}' 그룹을 지울까요?`}
          lines={[
            `${kind ? DEL_KIND_TEXT[kind] : ''}${g.mail ? ` · ${g.mail}` : ''} · 회원 ${info && info.members !== undefined ? `${info.members}명` : '(읽지 못함)'}`,
            ...strong,
            ...chk.warns,
            ...(data.test ? ['테스트 주소라 실제로 지우지 않고 시험 기록만 남깁니다.'] : [])
          ]}
          danger
          okText={kind === 'mail' ? '다음(실행기로 지우기)' : '지우기'}
          okDisabled={!nameOk || (strong.length > 0 && !ack)}
          extra={
            <div style={{ marginTop: 10 }}>
              {strong.length > 0 && <Checkbox label="위 경고를 읽었고, 그래도 지웁니다" checked={ack} onChange={(_, c) => setAck(!!c)} styles={{ root: { marginBottom: 8 } }} />}
              <TextField label={`확인을 위해 그룹 이름 '${g.displayName}'을(를) 그대로 적어 주세요`} value={typed} onChange={(_, v) => setTyped(v || '')} autoComplete="off" />
            </div>
          }
          onOk={() => run().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
      {restoreAsk && (
        <ConfirmRun
          title={`'${restoreAsk.displayName}' 그룹을 되살릴까요?`}
          lines={[
            '지울 때의 회원·소유자·메일 주소·Teams 팀·SharePoint 사이트가 함께 돌아옵니다(몇 분~하루 걸릴 수 있음).',
            '같은 메일 주소를 그사이 다른 그룹이 쓰고 있으면 되살리지 못합니다.'
          ]}
          okText="되살리기"
          onOk={() => restore(restoreAsk).catch(() => undefined)}
          onDismiss={() => setRestoreAsk(undefined)}
        />
      )}
    </div>
  );
}
