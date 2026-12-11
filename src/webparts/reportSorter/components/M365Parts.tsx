import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, IComboBoxOption, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { writeTemplate } from '../services/newYearTemplate';
import { isoDate } from '../services/dates';
import { friendlyError } from '../services/graph';
import { ISaSku, skuName } from '../services/studentAccounts';
import { CenterCall, ICGroup, ICUser, addTargets, groupBlockReason, isMailOnlyGroup, licenseNames, loadGroupUserIds, passwordRows, searchCenterUsers, userTags } from '../services/m365Center';

/** 관리센터 여러 탭이 함께 쓰는 학교 자료 */
export interface ICenterData {
  users: ICUser[];
  groups: ICGroup[];
  groupMap: { [id: string]: ICGroup };
  skus: ISaSku[];
  me: { id: string; name: string; mail: string };
  call: CenterCall;
  test: boolean;
  canWrite: boolean;
}

export const when = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? iso : `${isoDate(d)} ${d.toTimeString().slice(0, 5)}`;
};

const userText = (u: ICUser): string => `${u.displayName} · ${u.userPrincipalName}${u.department ? ` · ${u.department}` : ''}`;

/** 그룹 고르기(여러 개). 회원을 앱에서 바꿀 수 없는 그룹도 고를 수는 있다(미리 보기에서 이유·명령을 보여 줌) */
export function GroupMulti(p: { label: string; groups: ICGroup[]; value: string[]; onChange: (v: string[]) => void; placeholder?: string; disabled?: boolean }): React.ReactElement {
  const options: IComboBoxOption[] = React.useMemo(
    () =>
      p.groups
        .slice()
        .sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko'))
        .map((g) => ({ key: g.id, text: `${g.displayName}${g.mail ? ` (${g.mail})` : ''}${groupBlockReason(g) ? (isMailOnlyGroup(g) ? ' · 메일 그룹' : ' · 앱에서 못 바꿈') : ''}` })),
    [p.groups]
  );
  return (
    <AppComboBox
      label={p.label}
      multiSelect
      allowFreeform
      autoComplete="on"
      disabled={p.disabled}
      placeholder={p.placeholder || '그룹 이름을 적어 찾기'}
      options={options}
      selectedKey={p.value}
      onChange={(_, o) => {
        if (!o) return;
        const k = String(o.key);
        p.onChange(o.selected ? p.value.concat(p.value.indexOf(k) < 0 ? [k] : []) : p.value.filter((x) => x !== k));
      }}
    />
  );
}

/** 라이선스 여러 개 고르기(남은 수와 함께) */
export function SkuChecks(p: { skus: ISaSku[]; value: string[]; onChange: (v: string[]) => void; showLeft?: boolean; disabled?: boolean }): React.ReactElement {
  if (!p.skus.length) return <div className={styles.muted}>학교 라이선스(구독)를 읽지 못했거나 없습니다.</div>;
  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
      {p.skus.map((s) => (
        <Checkbox
          key={s.skuId}
          disabled={p.disabled}
          label={`${skuName(s)}${p.showLeft === false ? '' : ` · 남은 ${Math.max(0, s.enabled - s.consumed)}개`}`}
          checked={p.value.indexOf(s.skuId) >= 0}
          onChange={(_, c) => p.onChange(c ? p.value.concat([s.skuId]) : p.value.filter((x) => x !== s.skuId))}
        />
      ))}
    </div>
  );
}

/** 한 사람 고르기(관리자·상사) */
export function UserPick(p: { label: string; users: ICUser[]; value?: string; onChange: (u?: ICUser) => void; disabled?: boolean }): React.ReactElement {
  const [q, setQ] = React.useState('');
  const found = q.trim() ? searchCenterUsers(p.users.filter((u) => u.accountEnabled !== false), q, 20) : [];
  const cur = p.users.find((u) => u.id === p.value);
  const options: IComboBoxOption[] = (cur && !found.some((u) => u.id === cur.id) ? [cur] : []).concat(found).map((u) => ({ key: u.id, text: userText(u) }));
  return (
    <AppComboBox
      label={p.label}
      allowFreeform
      autoComplete="off"
      disabled={p.disabled}
      placeholder="이름이나 메일을 적어 찾기"
      options={options}
      selectedKey={p.value || null}
      text={cur && !q ? userText(cur) : undefined}
      onInputValueChange={(t) => setQ(t || '')}
      onChange={(_, o) => {
        setQ('');
        p.onChange(o ? p.users.find((u) => u.id === String(o.key)) : undefined);
      }}
    />
  );
}

/**
 * 대상 계정 고르기: 이름·메일로 찾아 넣기, 그룹 회원 한꺼번에 넣기, 표에서 빼기.
 * 대상 표는 이름·계정·부서·라이선스·꼬리표(학생·동기화 등)를 줄바꿈해 다 보인다.
 */
export function TargetPicker(p: { data: ICenterData; list: ICUser[]; onChange: (l: ICUser[]) => void; disabled?: boolean; roles?: { [id: string]: string[] } }): React.ReactElement {
  const { data } = p;
  const [q, setQ] = React.useState('');
  const [gid, setGid] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const found = q.trim() ? searchCenterUsers(data.users, q, 30) : [];
  const has: { [id: string]: boolean } = {};
  p.list.forEach((u) => (has[u.id] = true));
  const add = (more: ICUser[], what: string): void => {
    const r = addTargets(p.list, more);
    p.onChange(r.list);
    setMsg({
      ok: r.over === 0,
      text: `${what}: ${r.added}명을 넣었습니다${more.length - r.added - r.over > 0 ? `(이미 있는 ${more.length - r.added - r.over}명 빼고)` : ''}.${r.over ? ` 한 번에 ${p.list.length + r.added}명까지라 ${r.over}명은 넣지 못했습니다.` : ''}`
    });
  };
  const addGroup = async (): Promise<void> => {
    const g = gid ? data.groupMap[gid] : undefined;
    if (!g) return;
    setBusy(true);
    setMsg(undefined);
    try {
      const ids = await loadGroupUserIds(data.call, g.id);
      const byId: { [id: string]: ICUser } = {};
      data.users.forEach((u) => (byId[u.id] = u));
      const list = ids.map((id) => byId[id]).filter((u) => !!u);
      if (!list.length) setMsg({ ok: false, text: `'${g.displayName}'에 사람 회원이 없습니다(그룹 안의 그룹은 넣지 않습니다).` });
      else add(list, `'${g.displayName}' 회원`);
    } catch (e) {
      setMsg({ ok: false, text: `그룹 회원을 읽지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
    }
  };
  const groupOptions: IComboBoxOption[] = React.useMemo(
    () => data.groups.slice().sort((a, b) => (a.displayName || '').localeCompare(b.displayName || '', 'ko')).map((g) => ({ key: g.id, text: `${g.displayName}${g.mail ? ` (${g.mail})` : ''}` })),
    [data.groups]
  );
  return (
    <div>
      <div className={styles.mcPickRow}>
        <div style={{ flex: '1 1 260px', minWidth: 220 }}>
          <SearchBox placeholder="이름·메일·부서로 찾기" value={q} onChange={(_, v) => setQ(v || '')} disabled={p.disabled} aria-label="계정 찾기" />
        </div>
        <div style={{ flex: '1 1 260px', minWidth: 220, display: 'flex', gap: 6, alignItems: 'flex-end' }}>
          <div style={{ flex: 1 }}>
            <AppComboBox
              allowFreeform
              autoComplete="on"
              placeholder="그룹 회원 모두 넣기: 그룹 찾기"
              options={groupOptions}
              selectedKey={gid || null}
              disabled={p.disabled}
              onChange={(_, o) => setGid(o ? String(o.key) : undefined)}
            />
          </div>
          <DefaultButton text="회원 넣기" disabled={!gid || busy || p.disabled} onClick={() => addGroup().catch(() => undefined)} />
        </div>
      </div>
      {busy && <Spinner size={SpinnerSize.small} label="그룹 회원을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {found.length > 0 && (
        <div className={styles.mcFound}>
          {found.map((u) => (
            <div key={u.id} className={styles.mcFoundRow}>
              <div style={{ flex: 1, minWidth: 0, wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
                <b>{u.displayName}</b> <span className={styles.muted}>{u.userPrincipalName}</span>
                {u.department && <span className={styles.muted}> · {u.department}</span>}
                {userTags(u, { me: data.me, roles: p.roles }).map((t) => (
                  <span key={t} className={styles.mcTag}>
                    {t}
                  </span>
                ))}
              </div>
              <DefaultButton text={has[u.id] ? '넣음' : '+ 넣기'} disabled={has[u.id] || p.disabled} onClick={() => add([u], u.displayName)} styles={{ root: { minWidth: 0, height: 28 } }} />
            </div>
          ))}
          {found.filter((u) => !has[u.id]).length > 1 && (
            <DefaultButton text={`찾은 ${found.filter((u) => !has[u.id]).length}명 모두 넣기`} disabled={p.disabled} onClick={() => add(found, '찾은 계정')} styles={{ root: { marginTop: 6 } }} />
          )}
        </div>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setMsg(undefined)} styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
          {msg.text}
        </MessageBar>
      )}
      <div className={styles.mcHead}>
        <b>고른 계정 {p.list.length}명</b>
        {p.list.length > 0 && <DefaultButton text="모두 빼기" disabled={p.disabled} onClick={() => p.onChange([])} styles={{ root: { minWidth: 0, height: 26 } }} />}
      </div>
      {p.list.length === 0 ? (
        <div className={styles.muted}>위에서 찾아 넣거나 그룹 회원을 넣어 주세요.</div>
      ) : (
        <div className={styles.tableWrap} style={{ maxHeight: 360, overflow: 'auto' }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>이름</th>
                <th>계정</th>
                <th>부서·직책</th>
                <th>라이선스</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {p.list.map((u) => (
                <tr key={u.id}>
                  <td className={styles.mcName}>
                    {u.displayName}
                    {userTags(u, { me: data.me, roles: p.roles }).map((t) => (
                      <span key={t} className={styles.mcTag}>
                        {t}
                      </span>
                    ))}
                  </td>
                  <td className={styles.mcWrap}>{u.userPrincipalName}</td>
                  <td className={styles.mcWrap}>{[u.department, u.jobTitle].filter((x) => !!x).join(' · ')}</td>
                  <td className={styles.mcWrap}>{licenseNames(u, data.skus) || <span className={styles.muted}>없음</span>}</td>
                  <td>
                    <button type="button" className={styles.chipX} aria-label={`${u.displayName} 빼기`} title="빼기" disabled={p.disabled} onClick={() => p.onChange(p.list.filter((x) => x.id !== u.id))}>
                      ✕
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/** 바꾼 비밀번호 보여 주기(한 번만. 앱에는 저장하지 않음) */
export function PasswordDialog(p: { list: { name: string; upn: string; password: string }[]; force: boolean; onDismiss: () => void }): React.ReactElement {
  const [copied, setCopied] = React.useState(false);
  const [saved, setSaved] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const text = p.list.map((x) => `${x.name}\t${x.upn}\t${x.password}`).join('\n');
  const copy = (): void => {
    try {
      const done = (): void => setCopied(true);
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text).then(done, () => setErr('복사하지 못했습니다. 엑셀로 받아 주세요.'));
      else setErr('복사하지 못했습니다. 엑셀로 받아 주세요.');
    } catch {
      setErr('복사하지 못했습니다. 엑셀로 받아 주세요.');
    }
  };
  const download = async (): Promise<void> => {
    try {
      const buf = await writeTemplate(
        [{ name: '임시 비밀번호', rows: passwordRows(p.list, p.force), headRow: 1 }],
        false,
        '임시 비밀번호',
        ['이 파일에는 비밀번호가 들어 있습니다. 본인에게 전달한 뒤 지워 주세요.', p.force ? '첫 로그인 때 새 비밀번호로 바꾸게 됩니다.' : ''].filter((x) => !!x),
        '앱에는 비밀번호를 남기지 않습니다.'
      );
      saveBlob(new Blob([buf], { type: XLSX_TYPE }), `임시 비밀번호 ${isoDate(new Date())}.xlsx`);
      setSaved(true);
    } catch (e) {
      setErr(`엑셀을 만들지 못했습니다. ${friendlyError(e)}`);
    }
  };
  return (
    <Dialog
      hidden={false}
      onDismiss={p.onDismiss}
      modalProps={{ isBlocking: true }}
      minWidth={340}
      maxWidth={720}
      dialogContentProps={{ type: DialogType.normal, title: '🔑 임시 비밀번호', subText: '이 창을 닫으면 다시 볼 수 없습니다. 복사하거나 엑셀로 받아 본인에게 따로 전해 주세요.' }}
    >
      <div className={styles.tableWrap} style={{ maxHeight: 320, overflow: 'auto' }}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>이름</th>
              <th>계정</th>
              <th>임시 비밀번호</th>
            </tr>
          </thead>
          <tbody>
            {p.list.map((x) => (
              <tr key={x.upn}>
                <td className={styles.mcName}>{x.name}</td>
                <td className={styles.mcWrap}>{x.upn}</td>
                <td>
                  <code className={styles.mcPw}>{x.password}</code>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} styles={{ root: { marginTop: 8 } }}>
          {err}
        </MessageBar>
      )}
      <DialogFooter>
        <DefaultButton text={copied ? '복사함 ✓' : '모두 복사'} onClick={copy} />
        <DefaultButton text={saved ? '받음 ✓' : '엑셀로 받기'} onClick={() => download().catch(() => undefined)} />
        <PrimaryButton text="다 전했습니다(닫기)" onClick={p.onDismiss} />
      </DialogFooter>
    </Dialog>
  );
}

/** 확인 창(숫자를 적어야 실행되는 위험한 일 포함) */
export function ConfirmRun(p: { title: string; lines: string[]; danger?: boolean; typeCount?: number; extra?: React.ReactNode; okText: string; onOk: () => void; onDismiss: () => void }): React.ReactElement {
  const [typed, setTyped] = React.useState('');
  const need = p.typeCount !== undefined ? String(p.typeCount) : '';
  const ok = !need || typed.replace(/\D/g, '') === need;
  return (
    <Dialog hidden={false} onDismiss={p.onDismiss} modalProps={{ isBlocking: true }} minWidth={320} maxWidth={560} dialogContentProps={{ type: DialogType.normal, title: p.title }}>
      <ul style={{ margin: 0, paddingLeft: 18, wordBreak: 'keep-all' }}>
        {p.lines.map((l, i) => (
          <li key={i}>{l}</li>
        ))}
      </ul>
      {p.extra}
      {need && (
        <div style={{ marginTop: 10 }}>
          <label htmlFor="mc-type" style={{ wordBreak: 'keep-all' }}>
            확인을 위해 계정 수 <b>{need}</b>을(를) 적어 주세요.
          </label>
          <input id="mc-type" className={styles.mcTypeBox} inputMode="numeric" value={typed} onChange={(e) => setTyped(e.target.value)} autoComplete="off" />
        </div>
      )}
      <DialogFooter>
        <DefaultButton text="취소" onClick={p.onDismiss} />
        <PrimaryButton text={p.okText} disabled={!ok} onClick={p.onOk} styles={p.danger ? { root: { background: '#b3261e', borderColor: '#b3261e' }, rootHovered: { background: '#8c1d18', borderColor: '#8c1d18' } } : undefined} />
      </DialogFooter>
    </Dialog>
  );
}

/** 명령 상자(복사 단추) */
export function ScriptBox(p: { title: string; script: string }): React.ReactElement {
  const [copied, setCopied] = React.useState(false);
  return (
    <div className={styles.mcScript}>
      <div style={{ display: 'flex', alignItems: 'center', gap: 8, justifyContent: 'space-between', flexWrap: 'wrap' }}>
        <b style={{ wordBreak: 'keep-all' }}>{p.title}</b>
        <DefaultButton
          text={copied ? '복사함 ✓' : '명령 복사'}
          styles={{ root: { minWidth: 0, height: 26 } }}
          onClick={() => {
            if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(p.script).then(() => setCopied(true), () => undefined);
          }}
        />
      </div>
      <pre>{p.script}</pre>
      <div className={styles.muted} style={{ fontSize: 12, wordBreak: 'keep-all' }}>
        PC의 PowerShell에서 실행합니다(처음 한 번 Install-Module ExchangeOnlineManagement). Exchange 관리자 역할이 있는 계정으로 로그인해 주세요.
      </div>
    </div>
  );
}
