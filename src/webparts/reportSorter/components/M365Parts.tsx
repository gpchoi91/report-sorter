import * as React from 'react';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, IComboBoxOption, MessageBar, MessageBarType, PrimaryButton, SearchBox, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { DetailText } from './ViewBoundary';
import { KEEP_ORDER_CLASS } from './dialogStyles';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { writeTemplate } from '../services/newYearTemplate';
import { isoDate } from '../services/dates';
import { friendlyError } from '../services/graph';
import { ISaSku, skuName } from '../services/studentAccounts';
import { CenterCall, ICGroup, ICUser, addTargets, isStudent, groupBlockReason, isMailOnlyGroup, licenseNames, loadGroupUserIds, matchPasted, passwordRows, searchCenterUsers, userTags } from '../services/m365Center';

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
  /** 권한 동의를 받고 라이선스 목록 다시 읽기 */
  loadSkus?: () => Promise<void>;
  /** 바꾸기를 실행기가 대신 함(내 계정에 관리자 역할 없음, 관리 › 실행기 자동 작업에서 켬) */
  viaRunner?: boolean;
  /** 학생을 넣을 수 없는 팀(그룹) id(noStudentTeamIds(settings), 12회차 g1) */
  noStudentTeams?: string[];
}

export const when = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? iso : `${isoDate(d)} ${d.toTimeString().slice(0, 5)}`;
};

/** 메일 주소: 단어 중간에서 끊지 않고 @ 앞에서만 줄을 바꾼다 */
export function Upn(p: { v: string }): React.ReactElement {
  const i = p.v.indexOf('@');
  if (i <= 0) return <span style={{ whiteSpace: 'nowrap' }}>{p.v}</span>;
  return (
    <span>
      <span style={{ whiteSpace: 'nowrap' }}>{p.v.slice(0, i)}</span>
      <wbr />
      <span style={{ whiteSpace: 'nowrap' }}>{p.v.slice(i)}</span>
    </span>
  );
}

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
      openOnType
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
export function SkuChecks(p: { skus: ISaSku[]; value: string[]; onChange: (v: string[]) => void; showLeft?: boolean; disabled?: boolean; onLoad?: () => Promise<void> }): React.ReactElement {
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  if (!p.skus.length)
    return (
      <div>
        <div className={styles.muted} style={{ wordBreak: 'keep-all' }}>
          학교 라이선스(구독) 목록은 권한 동의를 받은 뒤에 읽을 수 있습니다.
        </div>
        {p.onLoad && (
          <DefaultButton
            text={busy ? '읽는 중…' : '권한 받고 라이선스 목록 읽기'}
            disabled={busy || p.disabled}
            styles={{ root: { marginTop: 4 } }}
            onClick={() => {
              setBusy(true);
              setErr(undefined);
              p.onLoad!()
                .catch((e) => setErr(`읽지 못했습니다. ${friendlyError(e)}`))
                .finally(() => setBusy(false));
            }}
          />
        )}
        {err && <div className={styles.mcErr}><DetailText text={err} /></div>}
      </div>
    );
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
      openOnType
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
  const [who, setWho] = React.useState<'all' | 'student' | 'staff'>('all');
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [pasteOn, setPasteOn] = React.useState(false);
  const [paste, setPaste] = React.useState('');
  const hits = q.trim() ? searchCenterUsers(data.users, q, 31) : [];
  const found = hits.slice(0, 30);
  const more = hits.length > 30;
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
  const addPasted = (): void => {
    const r = matchPasted(data.users, paste);
    if (r.found.length) add(r.found, '붙여 넣은 목록');
    const bad: string[] = [];
    if (r.missing.length) bad.push(`못 찾음 ${r.missing.length}개: ${r.missing.slice(0, 10).join(', ')}${r.missing.length > 10 ? ' …' : ''}`);
    if (r.ambiguous.length) bad.push(`여러 계정과 맞아 넣지 않음 ${r.ambiguous.length}개(전체 주소로 적어 주세요): ${r.ambiguous.slice(0, 10).join(', ')}${r.ambiguous.length > 10 ? ' …' : ''}`);
    if (bad.length) setMsg({ ok: false, text: `${r.found.length ? `${r.found.length}명은 넣었습니다. ` : ''}${bad.join(' / ')}` });
    else if (!r.found.length) setMsg({ ok: false, text: '붙여 넣은 목록에서 찾은 계정이 없습니다.' });
    else setPaste('');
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
      const all = ids.map((id) => byId[id]).filter((u) => !!u);
      const list = who === 'all' ? all : all.filter((u) => (who === 'student') === isStudent(u));
      const skipped = all.length - list.length;
      if (!all.length) setMsg({ ok: false, text: `'${g.displayName}'에 사람 회원이 없습니다(그룹 안의 그룹은 넣지 않습니다).` });
      else if (!list.length) setMsg({ ok: false, text: `'${g.displayName}'에 ${who === 'student' ? '학생' : '학생이 아닌'} 회원이 없습니다.` });
      else add(list, `'${g.displayName}' ${who === 'student' ? '학생 ' : who === 'staff' ? '학생 아닌 ' : ''}회원${skipped ? `(${skipped}명은 고른 종류가 아니라 뺌)` : ''}`);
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
        <div style={{ flex: '1 1 260px', minWidth: 220, display: 'flex', gap: 6, alignItems: 'flex-end', flexWrap: 'wrap' }}>
          <div style={{ flex: '1 1 200px' }}>
            <AppComboBox
              allowFreeform
              autoComplete="on"
              openOnType
              placeholder="그룹 회원 모두 넣기: 그룹 찾기"
              options={groupOptions}
              selectedKey={gid || null}
              disabled={p.disabled}
              onChange={(_, o) => setGid(o ? String(o.key) : undefined)}
            />
          </div>
          <Dropdown
            ariaLabel="넣을 회원 종류"
            selectedKey={who}
            disabled={p.disabled}
            options={[
              { key: 'all', text: '모두' },
              { key: 'student', text: '학생만' },
              { key: 'staff', text: '학생 아닌 계정만' }
            ]}
            onChange={(_, o) => o && setWho(o.key as 'all' | 'student' | 'staff')}
            styles={{ root: { minWidth: 130 } }}
          />
          <DefaultButton text="회원 넣기" disabled={!gid || busy || p.disabled} onClick={() => addGroup().catch(() => undefined)} />
        </div>
      </div>
      <div style={{ marginTop: 6 }}>
        <button type="button" className={styles.linkBtn} aria-expanded={pasteOn} onClick={() => setPasteOn(!pasteOn)} disabled={p.disabled}>
          {pasteOn ? '▾' : '▸'} 주소·학번 목록 붙여 넣기
        </button>
      </div>
      {pasteOn && (
        <div style={{ marginTop: 4 }}>
          <TextField
            multiline
            rows={4}
            value={paste}
            disabled={p.disabled}
            onChange={(_, v) => setPaste(v || '')}
            ariaLabel="주소·학번 목록"
            placeholder={'엑셀에서 복사해 붙여 넣으세요. 한 줄에 하나씩(쉼표·띄어쓰기로 나눠도 됨)\n예: kim@학교주소, 26_30101, 30101(학번만 적으면 같은 학번이 하나일 때만)\n26_3* 처럼 끝에 *를 붙이면 그렇게 시작하는 계정 모두(예: 2026학년도 3학년)'}
          />
          <DefaultButton text="목록의 계정 넣기" disabled={!paste.trim() || p.disabled} onClick={addPasted} styles={{ root: { marginTop: 4 } }} />
        </div>
      )}
      {busy && <Spinner size={SpinnerSize.small} label="그룹 회원을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
      {found.length > 0 && (
        <div className={styles.mcFound}>
          {found.map((u) => (
            <div key={u.id} className={styles.mcFoundRow}>
              <div style={{ flex: 1, minWidth: 0, wordBreak: 'keep-all', overflowWrap: 'anywhere' }}>
                <b>{u.displayName}</b>{' '}
                <span className={styles.muted}>
                  <Upn v={u.userPrincipalName} />
                </span>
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
          {more && <div className={styles.muted} style={{ fontSize: 12, marginTop: 4, wordBreak: 'keep-all' }}>30명까지만 보입니다. 더 좁혀 찾거나, 그룹 회원 넣기·목록 붙여 넣기를 써 주세요.</div>}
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
                <th>MS 계정</th>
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
                  <td className={styles.mcMail}>
                    <Upn v={u.userPrincipalName} />
                  </td>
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
  // 계정 주소(학번) 순으로 나눠 주기 쉽게
  const list = p.list.slice().sort((a, b) => a.upn.localeCompare(b.upn));
  const text = list.map((x) => `${x.name}\t${x.upn}\t${x.password}`).join('\n');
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
        [{ name: '임시 비밀번호', rows: passwordRows(list, p.force), headRow: 1 }],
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
      modalProps={{ isBlocking: true, className: styles.reqDialog }}
      minWidth={340}
      maxWidth={720}
      dialogContentProps={{ type: DialogType.normal, title: '🔑 임시 비밀번호', subText: '이 창을 닫으면 다시 볼 수 없습니다. 복사하거나 엑셀로 받아 본인에게 따로 전해 주세요.' }}
    >
      <div className={styles.mcWarn} style={{ marginBottom: 8, wordBreak: 'keep-all' }}>
        ⚠ 단체 채팅방·메일로 한꺼번에 보내지 말고 본인에게만 전해 주세요. 받은 엑셀 파일은 다 전한 뒤 지워 주세요.
      </div>
      <div className={styles.mcPwCards}>
        {list.map((x) => (
          <div key={x.upn} className={styles.mcPwCard}>
            <b>{x.name}</b>{' '}
            <span className={styles.muted}>
              <Upn v={x.upn} />
            </span>
            <code className={styles.mcPw}>{x.password}</code>
          </div>
        ))}
      </div>
      <div className={`${styles.tableWrap} ${styles.mcPwTable}`} style={{ maxHeight: 320, overflow: 'auto' }}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>이름</th>
              <th>MS 계정</th>
              <th>임시 비밀번호</th>
            </tr>
          </thead>
          <tbody>
            {list.map((x) => (
              <tr key={x.upn}>
                <td className={styles.mcName}>{x.name}</td>
                <td className={styles.mcMail}>
                  <Upn v={x.upn} />
                </td>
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
          <DetailText text={err} />
        </MessageBar>
      )}
      <div className={styles.mcPwBtns}>
        <DefaultButton text={copied ? '복사함 ✓' : '모두 복사'} onClick={copy} />
        <DefaultButton text={saved ? '받음 ✓' : '엑셀로 받기'} onClick={() => download().catch(() => undefined)} />
        <PrimaryButton text="다 전했습니다(닫기)" onClick={p.onDismiss} />
      </div>
    </Dialog>
  );
}

/** 확인 창(숫자를 적어야 실행되는 위험한 일 포함) */
export function ConfirmRun(p: {
  title: string;
  lines: string[];
  danger?: boolean;
  typeCount?: number;
  extra?: React.ReactNode;
  okText: string;
  okDisabled?: boolean;
  onOk: () => void;
  onDismiss: () => void;
}): React.ReactElement {
  const [typed, setTyped] = React.useState('');
  const need = p.typeCount !== undefined ? String(p.typeCount) : '';
  const ok = !need || typed.replace(/\D/g, '') === need;
  return (
    <Dialog hidden={false} onDismiss={p.onDismiss} modalProps={{ isBlocking: true, className: styles.reqDialog }} minWidth={320} maxWidth={560} dialogContentProps={{ type: DialogType.normal, title: p.title }}>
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
      {/* M365 간편 관리센터 실행 확인(이 창)만 일부러 '취소'를 앞(좁은 화면에서는 위)에 둔다: 여러 계정을 한꺼번에 지우기·막기처럼
          되돌리기 어렵고 빨간 단추·계정 수 입력 확인까지 있는 창이라 손가락이 늘 닿는 자리에 실행 단추가 오지 않게(KEEP_ORDER_CLASS로
          '주 단추 위로' 규칙에서 뺌, R9U-3). 앱의 다른 확인 창·시트(메시지 지우기 등)는 앱 전체 규칙대로 주 단추가 위다(10회차 R10U-7: 이 창만 예외로 받아들임) */}
      <DialogFooter>
        <DefaultButton text="취소" onClick={p.onDismiss} />
        <PrimaryButton className={KEEP_ORDER_CLASS} text={p.okText} disabled={!ok || !!p.okDisabled} onClick={p.onOk} styles={p.danger ? { root: { background: '#b3261e', borderColor: '#b3261e' }, rootHovered: { background: '#8c1d18', borderColor: '#8c1d18' } } : undefined} />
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

/** 대표 비밀번호 저장 결과 막대(R3U-13, R3F-17): 잘 저장했으면 ok, 예전 파일이 휴지통에 남았으면 warn(저장 실패가 아님) */
export interface IPwSavedBar {
  level: 'ok' | 'warn' | 'err';
  text: string;
  /** 성공(ok) 뒤에 붙이는 권하는 말(흐린 둘째 줄, R4U-15) */
  sub?: string;
}

/** 휴지통에 남은 예전 파일을 지우는 '남은 일' 한 줄 */
export const PW_RECYCLE_TODO =
  "한 가지 남은 일: 앱 설정 사이트의 '휴지통'과 그 아래 '두 번째 단계 휴지통'(사이트 모음 관리자만 보임) 두 곳에서 '학생 대표 비밀번호.json'을 찾아 완전히 지워 주세요. 되살리면 예전 글자를 볼 수 있습니다. 학교 대표 비밀번호를 바꾸는 것도 권합니다.";

/**
 * 저장 결과를 막대로. head = 앞 문장(예: '대표 비밀번호를 저장했습니다.'). r이 예전 모양을 바꾼 결과가 아니면 head만.
 * 예전 파일이 휴지통에 남았으면 노랑(warn)으로 남은 일을 적고, 휴지통 없이 지웠으면 ok로 비밀번호 바꾸기를 권한다
 */
export function pwSavedBar(head: string, r: { converted?: boolean; inRecycleBin?: boolean } | undefined): IPwSavedBar {
  if (!r || !r.converted) return { level: 'ok', text: head };
  const conv = '예전에 글자 그대로 저장했던 파일을 파일에서 바로 읽히지 않는 모양으로 바꿨습니다.';
  if (r.inRecycleBin) return { level: 'warn', text: `${head} ${conv} ${PW_RECYCLE_TODO}` };
  return {
    level: 'ok',
    text: `${head} ${conv}`,
    sub: '예전 파일은 버전 기록과 함께 휴지통을 거치지 않고 지웠습니다. 폴더를 잠그기 전에 다른 분이 보았을 수 있으니 학교 대표 비밀번호를 바꾸는 것을 권합니다.'
  };
}

/**
 * 화면을 열 때 예전 모양 대표 비밀번호를 고친 결과 막대(R5U-12 ④). 바꿨으면 pwSavedBar와 같고,
 * 저장은 됐지만 이번에 예전 파일을 바꾼 것이 아니면(그사이 다른 기기가 먼저 고침) 성공 한 줄 + 권하는 말은 흐린 둘째 줄로
 * (권하는 말이 초록 성공 글 속에 묻히지 않게)
 */
export function legacyPwBar(r: { converted?: boolean; inRecycleBin?: boolean } | undefined): IPwSavedBar {
  if (r && r.converted) return pwSavedBar('대표 비밀번호 파일을 새 모양으로 다시 저장했습니다.', r);
  return {
    level: 'ok',
    text: '대표 비밀번호를 새 모양으로 다시 저장했습니다.',
    sub: '폴더를 잠그기 전에 다른 분이 예전 파일을 보았을 수 있으니 학교 대표 비밀번호를 바꾸는 것을 권합니다.'
  };
}

/** 막대 글 색: ok 초록(성공), warn 노랑, err 빨강(R4U-15: 성공을 흐린 글로 보이지 않게) */
export function pwBarClass(level: IPwSavedBar['level']): string {
  return level === 'err' ? styles.mcErr : level === 'warn' ? styles.trWarnText : styles.okText;
}
