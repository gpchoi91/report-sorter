import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { DetailText } from './ViewBoundary';
import { friendlyError } from '../services/graph';
import { audit } from '../services/audit';
import { currentSchoolYear } from '../services/classify';
import { parseId } from '../services/enrollment';
import { IPrimaryPassword, loadPrimaryPasswordInfo } from '../services/primaryPassword';
import { displayNameOf, skuName, splitKoreanName } from '../services/studentAccounts';
import { checkPassword } from '../services/classPassword';
import { ICApplyResult, ICGroup, ICUser, INewUser, INewUserOpts, createCenterUsers, ensureCenterScopes, groupBlockReason, isMailOnlyGroup, licenseGroupsFor, newUserProblems } from '../services/m365Center';
import { classGroup, studentDomain, studentNameFormat, studentPrefix, studentSku } from '../services/enrollAccounts';
import { cleanClubs, IClubEdit } from '../services/clubEdit';
import { clubSaveCountText, clubSaveCounts, clubSaveText, clubSaveTone, editClubs } from '../services/myClassStore';
import { clubRosterOf } from '../services/clubRoster';
import { ConfirmRun, GroupMulti, PasswordDialog, SkuChecks, UserPick } from './M365Parts';
import { ITabProps, ResultBox } from './M365CenterView';
import { MailAfterCreate } from './M365MailAfter';
import { IMailAfterItem } from '../services/m365Center';
import { isNoStudentGroup } from '../services/noStudentGroups';
import { ClubInput, clubPlaceText, useClubDir } from './ClubInput';

export interface IStudentRow {
  id: string;
  /** 성(비우면 이름 칸에서 나눔) */
  surname: string;
  /** 이름(성 빼고). 성 칸이 비어 있으면 성까지 적은 이름으로 본다 */
  givenName: string;
  /** 표시 이름(비우면 학생 계정 규칙대로) */
  name: string;
  /** 계정 주소 앞부분(비우면 앞자리_학번) */
  local: string;
  /** 직함(비우면 학생) */
  jobTitle: string;
  office: string;
  club: string;
}
const blank = (): IStudentRow => ({ id: '', surname: '', givenName: '', name: '', local: '', jobTitle: '', office: '', club: '' });
const filled = (r: IStudentRow): boolean => [r.id, r.surname, r.givenName, r.name, r.local, r.jobTitle, r.office, r.club].some((x) => !!String(x || '').trim());

/** 성·이름(성 빼고)과 전체 이름. 성 칸이 비면 이름 칸을 전체 이름으로 보고 나눈다 */
export function studentNameParts(r: Pick<IStudentRow, 'surname' | 'givenName'>): { surname: string; givenName: string; full: string } {
  const sn = String(r.surname || '').trim();
  const gn = String(r.givenName || '').trim();
  if (sn) return { surname: sn, givenName: gn, full: `${sn}${gn}` };
  const sp = splitKoreanName(gn);
  return sp.surname ? { surname: sp.surname, givenName: sp.givenName, full: gn } : { surname: '', givenName: gn, full: gn };
}

type StudentKey = keyof IStudentRow;
/** 머리글 칸 → 칸 이름('이름'은 성 칸이 있으면 성 뺀 이름, 없으면 전체 이름이라 같은 칸) */
function studentHeadKey(h: string): StudentKey | undefined {
  const k = String(h || '').replace(/[\s()（）·]/g, '');
  if (/^(학번)$/.test(k)) return 'id';
  if (/^(성|성씨)$/.test(k)) return 'surname';
  if (/^(이름|이름성빼고|성뺀이름|이름만|성명)$/.test(k)) return 'givenName';
  if (/^(표시이름|표시명)$/.test(k)) return 'name';
  if (/^(계정|계정주소|아이디|id|메일|메일주소|upn)$/i.test(k)) return 'local';
  if (/^(직함|직책)$/.test(k)) return 'jobTitle';
  if (/^(사무실|사무실위치|교실)$/.test(k)) return 'office';
  if (/^(동아리|동아리명)$/.test(k)) return 'club';
  return undefined;
}

/**
 * 붙여 넣은 줄. 머리글 줄(학번·성·이름·표시 이름·계정 주소·직함·사무실·동아리)이 있으면 그 순서로 읽고,
 * 없으면 학번 ⇥ 이름 ⇥ 동아리(예전 순서)로 읽는다
 */
export function parseStudentPaste(text: string, domain?: string): IStudentRow[] {
  const lines = String(text || '')
    .split(/\r?\n/)
    .map((l) => l.split('\t').map((x) => x.trim()))
    .filter((c) => c.some((x) => !!x));
  const headOf = (c: string[]): (StudentKey | undefined)[] | undefined => {
    const keys = c.map(studentHeadKey);
    return keys.filter((x) => !!x).length >= 2 || keys[0] === 'id' ? keys : undefined;
  };
  const keys: (StudentKey | undefined)[] = (lines.length && headOf(lines[0])) || ['id', 'givenName', 'club'];
  const dom = String(domain || '').toLowerCase();
  return lines
    .filter((c) => !headOf(c))
    .map((c) => {
      const r = blank();
      keys.forEach((k, i) => {
        if (!k || !c[i]) return;
        if (k === 'id') r.id = c[i].replace(/\s/g, '');
        else if (k === 'local') {
          const a = c[i].toLowerCase();
          r.local = a.indexOf('@') > 0 && (!dom || a.split('@')[1] === dom) ? a.split('@')[0] : a.replace(/@.*$/, '');
        } else r[k] = c[i];
      });
      return r;
    });
}

/**
 * 계정 만들기 › 학생(학번·이름만 적으면 학생 계정 규칙대로): 주소는 다른 학생 계정과 같은 모양(앞자리_학번),
 * 표시 이름·부서(N학년 N반)·직함(학생)·학생 라이선스·반 그룹·학교 대표 비밀번호를 학적변동 계정과 같게 채운다.
 * 성·표시 이름·계정 주소·직함·사무실은 비우면 자동값(흐리게 보임), 적으면 적은 값. 라이선스·그룹·상사는 모두에게 함께.
 * 만든 뒤 동아리를 학생 시트 동아리 칸에 적는다(학생 줄이 아직 없으면 대기, 담당 교사는 동아리 목록에서 저절로).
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
  const clubs = useClubDir(graph, app, [prefix]);

  const [rows, setRows] = React.useState<IStudentRow[]>([blank()]);
  const [paste, setPaste] = React.useState('');
  const [lic, setLic] = React.useState<string[] | undefined>();
  const defSku = React.useMemo(() => studentSku(data.users, data.skus), [data.users, data.skus]);
  /** 라이선스: 고르기 전에는 학생 라이선스 하나 */
  const licNow = lic !== undefined ? lic : defSku ? [defSku] : [];
  /** 반 그룹 말고 더 넣을 그룹: 고르기 전에는 고른 라이선스를 주는 그룹(2.3.4) */
  const [grp, setGrp] = React.useState<string[] | undefined>();
  const licKey = licNow.join(',');
  const licGroups = React.useMemo(() => {
    const out: ICGroup[] = [];
    licNow.forEach((sku) => licenseGroupsFor(data.groups, sku, data.noStudentTeams || []).forEach((g) => out.indexOf(g) < 0 && out.push(g)));
    return out;
  }, [data.groups, licKey, data.noStudentTeams]);
  const grpNow = grp !== undefined ? grp : licGroups.map((g) => g.id);
  const [mgr, setMgr] = React.useState<ICUser | undefined>();
  // 학생 계정이라 학생을 넣을 수 없는 팀(학교 전체 팀 등)은 고를 수 없게 뺀다(메일 그룹 등 다른 그룹은 그대로, 12회차 g1)
  const editable = data.groups.filter((g) => !g.membershipRule && !isNoStudentGroup(g.id, data.noStudentTeams));
  /** 메일 그룹은 앱(Graph)에서 못 넣어 만든 뒤 실행기로 넣는다(2.3.5) */
  const isMailId = (id: string): boolean => !!data.groupMap[id] && isMailOnlyGroup(data.groupMap[id]);
  const [mailAfter, setMailAfter] = React.useState<IMailAfterItem[] | undefined>();
  const [pwInfo, setPwInfo] = React.useState<IPrimaryPassword | undefined>();
  const [pwErr, setPwErr] = React.useState<string | undefined>();
  const [pwMode, setPwMode] = React.useState<'same' | 'random'>('same');
  const [force, setForce] = React.useState(true);
  const [ask, setAsk] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  useLeaveGuard(!!busy);
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [note, setNote] = React.useState<string | undefined>();
  const [clubNote, setClubNote] = React.useState<{ ok: boolean; warn?: boolean; text: string } | undefined>();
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
  // 적던 학생이 있으면 떠나기 전에 묻는다(만든 줄은 저절로 비워지므로 남은 줄은 아직 안 만든 것)
  useLeaveGuard((list.length > 0 || !!paste.trim()) && 'dirty');
  const autoLocal = (r: IStudentRow): string => (prefix ? `${prefix}_${r.id.trim()}` : r.id.trim());
  const local = (r: IStudentRow): string => (r.local.trim() ? r.local.trim().toLowerCase().replace(/@.*$/, '') : autoLocal(r).toLowerCase());
  const autoName = (r: IStudentRow): string => displayNameOf(nameFormat, r.id.trim(), studentNameParts(r).full);
  const fullName = (r: IStudentRow): string => studentNameParts(r).full;
  const asNew = (r: IStudentRow): INewUser => {
    const k = parseId(r.id);
    const sp = studentNameParts(r);
    return {
      name: r.name.trim() || autoName(r),
      local: local(r),
      department: k ? `${k.grade}학년 ${k.cls}반` : '',
      jobTitle: r.jobTitle.trim() || '학생',
      surname: sp.surname,
      givenName: sp.givenName,
      officeLocation: r.office.trim(),
      businessPhones: ''
    };
  };
  const groupOf = (r: IStudentRow): { id: string; note?: string; mail?: ICGroup } => {
    const k = parseId(r.id);
    if (!k) return { id: '' };
    const g = classGroup(data.groups, k.grade, k.cls);
    if (!g.group) return { id: '', note: g.note };
    if (isMailOnlyGroup(g.group)) return { id: '', mail: g.group, note: `${g.group.displayName}은(는) 메일 그룹이라 만든 뒤 실행기로 바로 넣습니다.` };
    const why = groupBlockReason(g.group);
    return why ? { id: '', note: why } : { id: g.group.id, note: g.note };
  };
  const pwValue = pwMode === 'same' ? savedPw : '';
  const opts = (gid: string): INewUserOpts => ({
    domain,
    licenses: licNow,
    groups: (gid ? [gid] : []).concat(grpNow.filter((x) => x !== gid && !isMailId(x))),
    manager: mgr ? { id: mgr.id, name: mgr.displayName } : undefined,
    password: { mode: pwMode, same: pwValue, force },
    student: true
  });
  const probs = newUserProblems(list.map(asNew), opts(''), data.users, data.skus, data.groupMap, data.noStudentTeams);
  const ownProbs = (r: IStudentRow): string[] => {
    const out: string[] = [];
    if (!parseId(r.id)) out.push('학번은 다섯 자리(예: 20103)로 적어 주세요.');
    if (!fullName(r)) out.push('이름을 적어 주세요.');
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
  const set = (i: number, k: keyof IStudentRow, v: string): void => setRows(rows.map((r, j) => (j === i ? { ...r, [k]: v } : r)));

  const create = async (): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setAsk(false);
    setNote(undefined);
    setClubNote(undefined);
    setResults([]);
    setMailAfter(undefined);
    const todo = list.slice();
    try {
      setBusy('권한을 확인하는 중… (처음이면 동의 창이 뜹니다)');
      await ensureCenterScopes(data.call);
      setBusy('계정을 만드는 중… 끝날 때까지 이 화면을 닫지 마세요.');
      // 반 그룹이 반마다 달라 반 그룹별로 나눠 만든다
      const byGroup: { [gid: string]: IStudentRow[] } = {};
      todo.forEach((r) => (byGroup[groupOf(r).id] = (byGroup[groupOf(r).id] || []).concat([r])));
      const out: ICApplyResult[] = [];
      let done = 0;
      /** 뒤 반에서 멈춘 까닭(앞 반은 이미 만들었으므로 결과·비밀번호·메일 그룹·동아리는 그대로 이어서 한다) */
      let stopped: unknown;
      for (const gid of Object.keys(byGroup)) {
        const part = byGroup[gid];
        const base = done;
        try {
          const r = await createCenterUsers(p.deps((d) => setProgress({ done: base + d, total: todo.length })), part.map(asNew), opts(gid), { groups: data.groupMap, skus: data.skus });
          done += part.length;
          out.push(r);
        } catch (e) {
          if (!out.length) throw e;
          stopped = e;
          break;
        }
      }
      // 학교 대표 비밀번호는 창에 다시 보이지 않는다(모두가 아는 값)
      const shown = out.map((r) => ({ ...r, passwords: pwMode === 'same' ? [] : r.passwords }));
      setResults(shown);
      const pws = shown.reduce((a, r) => a.concat(r.passwords), [] as ICApplyResult['passwords']);
      if (pws.length) setPwShow(pws);
      const madeUpn = out.reduce((a, r) => a.concat(r.run.rows.filter((x) => x.steps.length && (x.steps[0].result === 'ok' || x.steps[0].result === 'simulated')).map((x) => x.upn.toLowerCase())), [] as string[]);
      const made = todo.filter((r) => madeUpn.indexOf(`${local(r).toLowerCase()}@${domain.toLowerCase()}`) >= 0);
      if (stopped) setNote(`학생 ${todo.length}명 가운데 ${made.length}명은 만들었고, 나머지는 만들지 못해 표에 남겨 두었습니다. 다시 눌러 주세요. ${friendlyError(stopped)}`);
      // 메일 그룹(반 메일 그룹·더 넣을 메일 그룹): 만든 계정을 실행기로 넣는다
      const mailExtra = grpNow.filter(isMailId).map((id) => data.groupMap[id]);
      const after: IMailAfterItem[] = made
        .map((r) => {
          const cg = groupOf(r).mail;
          const gs = (cg ? [cg] : []).concat(mailExtra.filter((g) => !cg || g.id !== cg.id));
          return { upn: `${local(r)}@${domain}`.toLowerCase(), name: asNew(r).name, groups: gs };
        })
        .filter((x) => x.groups.length > 0);
      if (after.length) setMailAfter(after);
      audit('m365', `학생 계정 만들기${data.test ? '(테스트)' : ''}`, made.length, out.some((r) => r.failed) ? `실패 ${out.reduce((a, r) => a + r.failed, 0)}` : undefined);
      // 동아리: 만든 학생만 적는다(학생 시트 동아리 칸, 줄이 아직 없으면 대기)
      const edits: IClubEdit[] = made.filter((r) => cleanClubs([r.club]).length).map((r) => ({ id: r.id.trim(), name: fullName(r), mode: 'set', clubs: cleanClubs([r.club]) }));
      if (edits.length && graph && app) {
        setBusy('동아리를 적는 중…');
        try {
          const c = await editClubs(graph, app.settingsLoc, clubs.year, edits, clubRosterOf(graph, app));
          // 학생 시트에 아직 줄이 없는 학생(새로 온 학생)은 대기에 두고, 줄이 생기면 저절로 넣는다
          const extra = clubSaveText(c);
          // 넣은 학생·대기에 둔 학생·넣지 못한 학생을 나눠 알린다(이번에 만든 학번만, 색도 그 수에 맞춤)
          const cnt = clubSaveCounts(c, edits.map((e) => e.id));
          const tone = c.saved ? clubSaveTone(cnt) : 'warning';
          setClubNote({
            ok: tone === 'success',
            warn: tone === 'warning',
            text: c.saved
              ? `동아리: ${clubSaveCountText(cnt)}${c.newClubs.length ? `(동아리 목록에 새로 더한 동아리: ${c.newClubs.join(', ')})` : ''}.${extra.length ? ` ${extra.join(' ')}` : ''}`
              : '동아리: 이미 같은 동아리라 바꾸지 않았습니다.'
          });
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
      setNote(friendlyError(e));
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
        학번·이름만 적으면 다른 학생 계정과 같은 모양으로 만듭니다(주소 {prefix ? `${prefix}_학번` : '학번'}@{domain}, 부서 N학년 N반, 직함 학생, 반 그룹). 흐리게 보이는 칸은 자동값이고, 적으면 적은 값으로 만듭니다. 동아리를 적으면 만든 뒤 {clubPlaceText(clubs)}에 들어가고, 담당 선생님은 동아리 목록에서 저절로 맞춰집니다.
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
              <th>성</th>
              <th>
                이름<span className={styles.muted} style={{ display: 'block', fontSize: 11, fontWeight: 400 }}>(성 빼고)</span>
              </th>
              <th>표시 이름</th>
              <th>MS 계정 주소</th>
              <th>직함</th>
              <th>사무실</th>
              <th>동아리</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => {
              const k = parseId(r.id);
              const g = groupOf(r);
              const sp = studentNameParts(r);
              return (
                <tr key={i}>
                  <td>
                    <TextField value={r.id} ariaLabel={`${i + 1}번째 학번`} placeholder="20103" onChange={(_, v) => set(i, 'id', (v || '').replace(/\s/g, ''))} disabled={!!busy} styles={{ root: { minWidth: 72 } }} />
                  </td>
                  <td>
                    <TextField value={r.surname} ariaLabel={`${i + 1}번째 성`} placeholder={r.surname ? '' : sp.surname} onChange={(_, v) => set(i, 'surname', v || '')} disabled={!!busy} styles={{ root: { minWidth: 48 } }} />
                  </td>
                  <td>
                    <TextField value={r.givenName} ariaLabel={`${i + 1}번째 이름`} onChange={(_, v) => set(i, 'givenName', v || '')} disabled={!!busy} styles={{ root: { minWidth: 80 } }} />
                  </td>
                  <td>
                    <TextField value={r.name} ariaLabel={`${i + 1}번째 표시 이름`} placeholder={k && sp.full ? autoName(r) : ''} onChange={(_, v) => set(i, 'name', v || '')} disabled={!!busy} styles={{ root: { minWidth: 110 } }} />
                  </td>
                  <td>
                    <TextField
                      value={r.local}
                      ariaLabel={`${i + 1}번째 계정 주소`}
                      placeholder={k ? autoLocal(r).toLowerCase() : ''}
                      suffix={`@${domain}`}
                      onChange={(_, v) => set(i, 'local', (v || '').trim())}
                      disabled={!!busy}
                      styles={{ root: { minWidth: 200 } }}
                    />
                    {k && (
                      <div className={styles.muted} style={{ fontSize: 12 }}>
                        {k.grade}학년 {k.cls}반{g.id && data.groupMap[g.id] ? ` · ${data.groupMap[g.id].displayName}` : ''}
                      </div>
                    )}
                    {g.note && (g.mail ? <div className={styles.muted} style={{ fontSize: 12 }}>📬 {g.note}</div> : <div className={styles.mcWarn}>⚠ {g.note}</div>)}
                    {rowProbs(i).map((x, j) => (
                      <div key={j} className={styles.mcErr}>
                        {x}
                      </div>
                    ))}
                  </td>
                  <td>
                    <TextField value={r.jobTitle} ariaLabel={`${i + 1}번째 직함`} placeholder="학생" onChange={(_, v) => set(i, 'jobTitle', v || '')} disabled={!!busy} styles={{ root: { minWidth: 64 } }} />
                  </td>
                  <td>
                    <TextField value={r.office} ariaLabel={`${i + 1}번째 사무실`} onChange={(_, v) => set(i, 'office', v || '')} disabled={!!busy} styles={{ root: { minWidth: 72 } }} />
                  </td>
                  <td>
                    <ClubInput value={r.club} onChange={(v) => set(i, 'club', v)} dir={clubs.dir} disabled={!!busy} compact />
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
          학번 · 이름 · 동아리 순서의 칸을 복사해 붙여 넣습니다(동아리는 비워도 됩니다). 성·표시 이름·계정 주소·직함·사무실까지 넣으려면 머리글 줄(학번, 성, 이름, 표시 이름, 계정 주소, 직함, 사무실, 동아리)을 함께 복사하면 그 머리글대로 읽습니다.
        </p>
        <TextField multiline rows={4} value={paste} onChange={(_, v) => setPaste(v || '')} placeholder="여기에 붙여 넣기" disabled={!!busy} />
        <DefaultButton
          text="표에 넣기"
          disabled={!paste.trim() || !!busy}
          styles={{ root: { marginTop: 4 } }}
          onClick={() => {
            setRows(rows.filter(filled).concat(parseStudentPaste(paste, domain)).slice(0, 100));
            setPaste('');
          }}
        />
      </details>

      <h4 className={styles.mySetHead}>모두에게 함께</h4>
      <div className={styles.mcTasks}>
        <div className={styles.mcTask}>
          <div className={styles.mcSub}>🪪 라이선스</div>
          <SkuChecks skus={data.skus} value={licNow} onChange={setLic} disabled={!!busy} onLoad={data.loadSkus} />
          {defSku && <div className={styles.muted} style={{ fontSize: 12, marginTop: 4 }}>처음에는 다른 학생 계정이 쓰는 라이선스가 골라져 있습니다.</div>}
        </div>
        <div className={styles.mcTask}>
          <GroupMulti label="👥 넣을 그룹(반 그룹 말고 더)" groups={editable} value={grpNow} onChange={setGrp} disabled={!!busy} />
          {grp === undefined && licGroups.length > 0 && <div className={styles.muted}>고른 라이선스를 주는 그룹이라 미리 골랐습니다. 빼려면 목록에서 체크를 푸세요. 메일 그룹은 만든 뒤 실행기로 넣습니다.</div>}
          <UserPick label="🧑‍💼 관리자(상사)" users={data.users} value={mgr && mgr.id} onChange={setMgr} disabled={!!busy} />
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
          <DetailText text={note} />
        </MessageBar>
      )}
      {clubNote && (
        <MessageBar messageBarType={clubNote.ok ? MessageBarType.success : clubNote.warn ? MessageBarType.warning : MessageBarType.error} isMultiline onDismiss={() => setClubNote(undefined)} styles={{ root: { marginTop: 8 } }}>
          {clubNote.text}
        </MessageBar>
      )}
      {results.map((r, i) => (
        <ResultBox key={i} r={r} onShowPw={r.passwords.length ? () => setPwShow(r.passwords) : undefined} />
      ))}
      {mailAfter && graph && app && <MailAfterCreate key={mailAfter.map((x) => x.upn).join()} graph={graph} app={app} items={mailAfter} source="간편 관리센터 계정 만들기" allowed={p.runner && p.runner.allowed} autoStart />}
      {ask && (
        <ConfirmRun
          title={`학생 계정 ${list.length}개를 만들까요?`}
          lines={[
            list
              .slice(0, 5)
              .map((r) => `${asNew(r).name}(${local(r)}@${domain})`)
              .join(', ') + (list.length > 5 ? ` 외 ${list.length - 5}명` : ''),
            licNow.length ? `라이선스: ${licNow.map((id) => skuName(data.skus.find((s) => s.skuId === id) || { skuPartNumber: id })).join(', ')}` : '라이선스는 주지 않습니다.',
            grpNow.length ? `반 그룹과 함께 넣을 그룹: ${grpNow.map((id) => (data.groupMap[id] ? `${data.groupMap[id].displayName}${isMailId(id) ? '(메일 그룹: 만든 뒤 실행기로 넣음)' : ''}` : id)).join(', ')}` : '',
            list.some((r) => !!groupOf(r).mail) ? '반 그룹이 메일 그룹이면 만든 뒤 실행기로 바로 넣습니다.' : '',
            mgr ? `관리자(상사): ${mgr.displayName}` : '',
            pwMode === 'same' ? '처음 비밀번호는 학교 대표 비밀번호입니다.' : '만든 비밀번호는 다음 창에서 한 번만 보입니다.',
            list.some((r) => cleanClubs([r.club]).length) ? `만든 뒤 동아리를 ${clubPlaceText(clubs)}에 적습니다.` : '',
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
