import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { currentSchoolYear } from '../services/classify';
import { parseId } from '../services/enrollment';
import { IPrimaryPassword, loadPrimaryPasswordInfo } from '../services/primaryPassword';
import { displayNameOf, skuName, splitKoreanName } from '../services/studentAccounts';
import { checkPassword } from '../services/classPassword';
import { ICApplyResult, INewUser, INewUserOpts, createCenterUsers, ensureCenterScopes, groupBlockReason, isMailOnlyGroup, newUserProblems } from '../services/m365Center';
import { classGroup, studentDomain, studentNameFormat, studentPrefix, studentSku } from '../services/enrollAccounts';
import { cleanClubs, IClubEdit } from '../services/clubEdit';
import { editClubs } from '../services/myClassStore';
import { ConfirmRun, PasswordDialog } from './M365Parts';
import { ITabProps, ResultBox } from './M365CenterView';
import { ClubInput, useClubDir } from './ClubInput';

interface IRow {
  id: string;
  name: string;
  club: string;
}
const blank = (): IRow => ({ id: '', name: '', club: '' });
const filled = (r: IRow): boolean => !!(r.id.trim() || r.name.trim() || r.club.trim());

/** 붙여 넣은 줄(학번 ⇥ 이름 ⇥ 동아리). 머리글 줄은 뺀다 */
export function parseStudentPaste(text: string): IRow[] {
  return String(text || '')
    .split(/\r?\n/)
    .map((l) => l.split('\t').map((x) => x.trim()))
    .filter((c) => c.some((x) => !!x))
    .filter((c) => !/^학번$/.test((c[0] || '').replace(/\s/g, '')))
    .map((c) => ({ id: (c[0] || '').replace(/\s/g, ''), name: c[1] || '', club: c[2] || '' }));
}

/**
 * 계정 만들기 › 학생(학번·이름·동아리만 적으면 학생 계정 규칙대로): 주소는 다른 학생 계정과 같은 모양(앞자리_학번),
 * 표시 이름·부서(N학년 N반)·직함(학생)·학생 라이선스·반 그룹·학교 대표 비밀번호를 학적변동 계정과 같게 채운다.
 * 만든 뒤 동아리를 학생 동아리 편성에 적는다(담당 교사는 동아리 목록에서 저절로).
 */
export function NewStudentBox(p: ITabProps): React.ReactElement {
  const { data } = p;
  const graph = p.runner && p.runner.graph;
  const app = p.runner && p.runner.app;
  const year = currentSchoolYear();
  const myDomain = ((app && app.me.userPrincipalName) || '').split('@')[1] || '';
  const prefix = React.useMemo(() => studentPrefix(data.users, year), [data.users, year]);
  const domain = React.useMemo(() => studentDomain(data.users, myDomain), [data.users, myDomain]);
  const nameFormat = React.useMemo(() => studentNameFormat(data.users), [data.users]);
  const yy = String(year % 100).padStart(2, '0');
  const prefixOff = !!prefix && prefix !== yy;
  const [prefixOk, setPrefixOk] = React.useState(false);
  const clubs = useClubDir(graph, app);

  const [rows, setRows] = React.useState<IRow[]>([blank()]);
  const [paste, setPaste] = React.useState('');
  const [sku, setSku] = React.useState<string | undefined>();
  const defSku = React.useMemo(() => studentSku(data.users, data.skus), [data.users, data.skus]);
  const skuNow = sku !== undefined ? sku : defSku || '';
  const [pwInfo, setPwInfo] = React.useState<IPrimaryPassword | undefined>();
  const [pwErr, setPwErr] = React.useState<string | undefined>();
  const [pwMode, setPwMode] = React.useState<'same' | 'random'>('same');
  const [force, setForce] = React.useState(true);
  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [clubNote, setClubNote] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [results, setResults] = React.useState<ICApplyResult[]>([]);
  const [pwShow, setPwShow] = React.useState<ICApplyResult['passwords'] | undefined>();
  const lock = React.useRef(false);
  React.useEffect(() => p.onBusy(!!busy), [busy]);
  React.useEffect(() => {
    if (!graph || !app) return;
    let live = true;
    loadPrimaryPasswordInfo(graph, app.settingsLoc)
      .then(
        (v) => live && setPwInfo(v),
        (e) => live && setPwErr(`저장한 대표 비밀번호를 읽지 못했습니다. ${friendlyError(e)}`)
      )
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, app && app.settingsLoc]);
  const savedPw = pwInfo ? pwInfo.password : '';

  const list = rows.filter(filled);
  const local = (r: IRow): string => (prefix ? `${prefix}_${r.id.trim()}` : r.id.trim());
  const asNew = (r: IRow): INewUser => {
    const k = parseId(r.id);
    const sp = splitKoreanName(r.name.trim());
    return {
      name: displayNameOf(nameFormat, r.id.trim(), r.name.trim()),
      local: local(r),
      department: k ? `${k.grade}학년 ${k.cls}반` : '',
      jobTitle: '학생',
      surname: sp.surname,
      givenName: sp.givenName,
      officeLocation: '',
      businessPhones: ''
    };
  };
  const groupOf = (r: IRow): { id: string; note?: string } => {
    const k = parseId(r.id);
    if (!k) return { id: '' };
    const g = classGroup(data.groups, k.grade, k.cls);
    if (!g.group) return { id: '', note: g.note };
    if (isMailOnlyGroup(g.group)) return { id: '', note: `${g.group.displayName}은(는) 메일 그룹이라 만든 뒤 학적변동 계정 화면에서 넣습니다.` };
    const why = groupBlockReason(g.group);
    return why ? { id: '', note: why } : { id: g.group.id, note: g.note };
  };
  const pwValue = pwMode === 'same' ? savedPw : '';
  const opts = (gid: string): INewUserOpts => ({ domain, licenses: skuNow ? [skuNow] : [], groups: gid ? [gid] : [], password: { mode: pwMode, same: pwValue, force }, student: true });
  const probs = newUserProblems(list.map(asNew), opts(''), data.users, data.skus, data.groupMap);
  const ownProbs = (r: IRow): string[] => {
    const out: string[] = [];
    if (!parseId(r.id)) out.push('학번은 다섯 자리(예: 20103)로 적어 주세요.');
    if (!r.name.trim()) out.push('이름을 적어 주세요.');
    if (list.filter((x) => x.id.trim() === r.id.trim()).length > 1) out.push('같은 학번이 두 줄 있습니다.');
    return out;
  };
  const rowProbs = (i: number): string[] => {
    const at = list.indexOf(rows[i]);
    return at >= 0 ? ownProbs(rows[i]).concat(probs[at] || []) : [];
  };
  const pwEmpty = pwMode === 'same' && !pwValue;
  const allProbs = probs.all.filter((m) => !(pwEmpty && m === checkPassword('')));
  const bad = !list.length || allProbs.length > 0 || list.some((r, i) => ownProbs(r).length > 0 || (probs[i] || []).length > 0) || pwEmpty || (prefixOff && !prefixOk);
  const set = (i: number, k: keyof IRow, v: string): void => setRows(rows.map((r, j) => (j === i ? { ...r, [k]: v } : r)));

  const create = async (): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setClubNote(undefined);
    setResults([]);
    const todo = list.slice();
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('계정을 만드는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      // 반 그룹이 반마다 달라 반 그룹별로 나눠 만든다
      const byGroup: { [gid: string]: IRow[] } = {};
      todo.forEach((r) => (byGroup[groupOf(r).id] = (byGroup[groupOf(r).id] || []).concat([r])));
      const out: ICApplyResult[] = [];
      let done = 0;
      for (const gid of Object.keys(byGroup)) {
        const part = byGroup[gid];
        const base = done;
        const r = await createCenterUsers(p.deps((d) => setProgress({ done: base + d, total: todo.length })), part.map(asNew), opts(gid), { groups: data.groupMap, skus: data.skus });
        done += part.length;
        out.push(r);
      }
      // 학교 대표 비밀번호는 창에 다시 보이지 않는다(모두가 아는 값)
      const shown = out.map((r) => ({ ...r, passwords: pwMode === 'same' ? [] : r.passwords }));
      setResults(shown);
      const pws = shown.reduce((a, r) => a.concat(r.passwords), [] as ICApplyResult['passwords']);
      if (pws.length) setPwShow(pws);
      const madeUpn = out.reduce((a, r) => a.concat(r.run.rows.filter((x) => x.steps.length && (x.steps[0].result === 'ok' || x.steps[0].result === 'simulated')).map((x) => x.upn.toLowerCase())), [] as string[]);
      const made = todo.filter((r) => madeUpn.indexOf(`${local(r).toLowerCase()}@${domain.toLowerCase()}`) >= 0);
      audit('m365', `학생 계정 만들기${data.test ? '(테스트)' : ''}`, made.length, out.some((r) => r.failed) ? `실패 ${out.reduce((a, r) => a + r.failed, 0)}` : undefined);
      // 동아리: 만든 학생만 학생 동아리 편성에 적는다
      const edits: IClubEdit[] = made.filter((r) => cleanClubs([r.club]).length).map((r) => ({ id: r.id.trim(), name: r.name.trim(), mode: 'set', clubs: cleanClubs([r.club]) }));
      if (edits.length && graph && app) {
        setBusy('동아리를 적는 중…');
        try {
          const c = await editClubs(graph, app.settingsLoc, clubs.year, edits);
          setClubNote({ ok: true, text: `동아리를 학생 동아리 편성에 적었습니다(${edits.length}명${c.newClubs.length ? `, 동아리 목록에 새로 더한 동아리: ${c.newClubs.join(', ')}` : ''}).` });
          clubs.reload();
        } catch (e) {
          setClubNote({ ok: false, text: `계정은 만들었지만 동아리를 적지 못했습니다. 계정 바꾸기의 동아리 칸에서 다시 적어 주세요. ${friendlyError(e)}` });
        }
      }
      setRows((cur) => {
        const left = cur.filter((x) => made.indexOf(x) < 0 && filled(x));
        return left.length ? left : [blank()];
      });
    } catch (e) {
      setNote(e instanceof Error ? e.message : friendlyError(e));
    } finally {
      await p.onDone().catch(() => undefined);
      setBusy(undefined);
      setProgress(undefined);
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
    }
  };

  if (!graph || !app) return <MessageBar messageBarType={MessageBarType.warning}>학생 계정 만들기를 열 수 없습니다. 화면을 다시 열어 주세요.</MessageBar>;
  return (
    <div>
      <p className={styles.muted} style={{ margin: '4px 0' }}>
        학번·이름만 적으면 다른 학생 계정과 같은 모양으로 만듭니다(주소 {prefix ? `${prefix}_학번` : '학번'}@{domain}, 부서 N학년 N반, 직함 학생, 반 그룹). 동아리를 적으면 만든 뒤 학생 동아리 편성에 들어가고, 담당 선생님은 동아리 목록에서 저절로 맞춰집니다.
      </p>
      {prefixOff && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 6 } }}>
          지금 학생 계정 주소 앞자리가 {prefix}_(으)로 올해({yy})와 다릅니다. 학생 계정 전환 전후라면 주소를 확인한 뒤 만들어 주세요.
          <Checkbox label="확인했습니다" checked={prefixOk} onChange={(_, c) => setPrefixOk(!!c)} disabled={!!busy} />
        </MessageBar>
      )}
      <h4 className={styles.mySetHead}>만들 학생</h4>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>학번</th>
              <th>이름</th>
              <th>동아리</th>
              <th>만들 계정</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => {
              const k = parseId(r.id);
              const g = groupOf(r);
              return (
                <tr key={i}>
                  <td>
                    <TextField value={r.id} ariaLabel={`${i + 1}번째 학번`} placeholder="20103" onChange={(_, v) => set(i, 'id', (v || '').replace(/\s/g, ''))} disabled={!!busy} styles={{ root: { minWidth: 80 } }} />
                  </td>
                  <td>
                    <TextField value={r.name} ariaLabel={`${i + 1}번째 이름`} onChange={(_, v) => set(i, 'name', v || '')} disabled={!!busy} styles={{ root: { minWidth: 90 } }} />
                  </td>
                  <td>
                    <ClubInput value={r.club} onChange={(v) => set(i, 'club', v)} dir={clubs.dir} disabled={!!busy} compact />
                  </td>
                  <td>
                    {k && r.name.trim() ? (
                      <div style={{ fontSize: 12 }}>
                        <div>
                          {local(r).toLowerCase()}@{domain}
                        </div>
                        <div className={styles.muted}>
                          {asNew(r).name} · {k.grade}학년 {k.cls}반{g.id && data.groupMap[g.id] ? ` · ${data.groupMap[g.id].displayName}` : ''}
                        </div>
                        {g.note && <div className={styles.mcWarn}>⚠ {g.note}</div>}
                      </div>
                    ) : (
                      <span className={styles.muted}>—</span>
                    )}
                    {rowProbs(i).map((x, j) => (
                      <div key={j} className={styles.mcErr}>
                        {x}
                      </div>
                    ))}
                  </td>
                  <td>
                    <button type="button" className={styles.chipX} aria-label={`${i + 1}번째 줄 지우기`} title="줄 지우기" disabled={!!busy || rows.length === 1} onClick={() => setRows(rows.filter((_, j) => j !== i))}>
                      ✕
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {clubs.err && <div className={styles.mcWarn}>⚠ {clubs.err}</div>}
      <div style={{ marginTop: 6 }}>
        <DefaultButton text="+ 줄 더하기" disabled={!!busy || rows.length >= 100} onClick={() => setRows(rows.concat([blank()]))} />
      </div>
      <details style={{ marginTop: 6 }}>
        <summary>엑셀에서 여러 명 붙여 넣기</summary>
        <p className={styles.muted} style={{ margin: '4px 0' }}>
          학번 · 이름 · 동아리 순서의 칸을 복사해 붙여 넣습니다(동아리는 비워도 됩니다).
        </p>
        <TextField multiline rows={4} value={paste} onChange={(_, v) => setPaste(v || '')} placeholder="여기에 붙여 넣기" disabled={!!busy} />
        <DefaultButton
          text="표에 넣기"
          disabled={!paste.trim() || !!busy}
          styles={{ root: { marginTop: 4 } }}
          onClick={() => {
            setRows(rows.filter(filled).concat(parseStudentPaste(paste)).slice(0, 100));
            setPaste('');
          }}
        />
      </details>

      <h4 className={styles.mySetHead}>모두에게 함께</h4>
      <div className={styles.mcTasks}>
        <div className={styles.mcTask}>
          <div className={styles.mcSub}>🪪 학생 라이선스</div>
          <Dropdown
            ariaLabel="학생 라이선스"
            selectedKey={skuNow}
            options={[{ key: '', text: '주지 않음' }].concat(data.skus.map((s) => ({ key: s.skuId, text: `${skuName(s)} (남은 ${Math.max(0, (s.enabled || 0) - (s.consumed || 0))}개)` })))}
            onChange={(_, o) => o && setSku(String(o.key))}
            disabled={!!busy}
          />
          {!data.skus.length && data.loadSkus && <DefaultButton style={{ marginTop: 6 }} text="권한 받고 라이선스 목록 읽기" onClick={() => data.loadSkus && data.loadSkus().catch((e) => setNote(friendlyError(e)))} />}
        </div>
        <div className={styles.mcTask}>
          <div className={styles.mcSub}>🔑 처음 비밀번호</div>
          <ChoiceGroup
            selectedKey={pwMode}
            disabled={!!busy}
            options={[
              { key: 'same', text: '학교 대표 비밀번호(학적변동 계정과 같음)' },
              { key: 'random', text: '학생마다 다른 임시 비밀번호' }
            ]}
            onChange={(_, o) => o && setPwMode(o.key as 'same' | 'random')}
          />
          {pwMode === 'same' && pwEmpty && <div className={styles.mcWarn}>⚠ {pwErr || '저장한 학교 대표 비밀번호가 없습니다. 학적변동 계정 화면 맨 위에서 먼저 정해 주세요.'}</div>}
          <Checkbox label="첫 로그인 때 새 비밀번호로 바꾸게 하기" checked={force} disabled={!!busy} onChange={(_, c) => setForce(!!c)} />
        </div>
      </div>
      {(list.length ? allProbs : []).map((x, i) => (
        <MessageBar key={i} messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {x}
        </MessageBar>
      ))}
      <div style={{ marginTop: 10 }}>
        <PrimaryButton text={`학생 계정 ${list.length}개 만들기`} disabled={!!busy || bad || !data.canWrite} onClick={() => setAsk(true)} />
      </div>
      {busy && (
        <div style={{ marginTop: 8 }}>
          {progress ? <ProgressIndicator label={busy} description={`${progress.done} / ${progress.total}명`} percentComplete={progress.total ? progress.done / progress.total : 0} /> : <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" style={{ justifyContent: 'flex-start' }} />}
        </div>
      )}
      {note && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          {note}
        </MessageBar>
      )}
      {clubNote && (
        <MessageBar messageBarType={clubNote.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setClubNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          {clubNote.text}
        </MessageBar>
      )}
      {results.map((r, i) => (
        <ResultBox key={i} r={r} onShowPw={r.passwords.length ? () => setPwShow(r.passwords) : undefined} />
      ))}
      {ask && (
        <ConfirmRun
          title={`학생 계정 ${list.length}개를 만들까요?`}
          lines={[
            list
              .slice(0, 5)
              .map((r) => `${r.name.trim()}(${local(r).toLowerCase()}@${domain})`)
              .join(', ') + (list.length > 5 ? ` 외 ${list.length - 5}명` : ''),
            skuNow ? `라이선스: ${skuName(data.skus.find((s) => s.skuId === skuNow) || { skuPartNumber: skuNow })}` : '라이선스는 주지 않습니다.',
            pwMode === 'same' ? '처음 비밀번호는 학교 대표 비밀번호입니다.' : '만든 비밀번호는 다음 창에서 한 번만 보입니다.',
            list.some((r) => cleanClubs([r.club]).length) ? '만든 뒤 동아리를 학생 동아리 편성에 적습니다.' : '',
            ...(data.test ? ['테스트 주소라 실제로 만들지 않고 시험 기록만 남깁니다.'] : [])
          ].filter((x) => !!x)}
          okText="만들기"
          onOk={() => create().catch(() => undefined)}
          onDismiss={() => setAsk(false)}
        />
      )}
      {pwShow && <PasswordDialog list={pwShow} force={force} onDismiss={() => setPwShow(undefined)} />}
    </div>
  );
}
