import * as React from 'react';
import { Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, effectiveAdmins } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { currentSchoolYear } from '../services/classify';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { appHomonyms, appTeacherNames, homonymLinks } from '../services/names';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { IClubRow, IStudentDetail, splitByClass } from '../services/myClass';
import { IImportResult, importDetails, parseClubUpload, parseDetailUpload, readClubs, readDetail, regrantAll, saveClubs } from '../services/myClassStore';
import { resolveTeacher } from '../services/myClassSend';
import { isTestEnv } from '../services/env';
import { Segment } from './LookupView';

/**
 * ⚙️ 관리 › 우리 반 자료(1.65.0): 학생 상세 정보(개인정보, 반별 파일 + 담임 권한)와 동아리 편성 올리기.
 * 새 학년도 바꾸기 기능도 같은 파일 모양(services/myClass.ts)으로 쓴다.
 */
export function AdminMyClass(props: { data: IAppData; graph: Graph; config: IAppConfig }): React.ReactElement {
  const { data, graph, config } = props;
  // 2월(학년도 바뀌기 전)에 새 학년도 자료를 미리 올릴 수 있게 학년도를 고른다
  const nowYear = currentSchoolYear();
  const [year, setYear] = React.useState(nowYear);
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [teacherErr, setTeacherErr] = React.useState<string | undefined>();
  const [ask, askEl] = useConfirm();
  const loadTeachers = (): void => {
    setTeacherErr(undefined);
    setTeachers(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then((l) => {
        if (!l.length) throw new Error('선생님 계정 목록이 비어 있습니다.');
        setTeachers(l);
      })
      .catch((e) => setTeacherErr(friendlyError(e)));
  };
  React.useEffect(loadTeachers, []);
  // 학교 계정 도메인: 선생님 계정 목록의 메일·로그인 주소 도메인 모두(UPN이 onmicrosoft.com이고 메일은 학교 도메인인 경우)
  const domain = React.useMemo(() => {
    const out: string[] = [];
    (teachers || []).forEach((t) =>
      [t.email, t.upn].forEach((m) => {
        const x = (m || '').toLowerCase();
        const d = x.indexOf('@') > 0 ? x.slice(x.lastIndexOf('@') + 1) : '';
        if (d && out.indexOf(d) < 0) out.push(d);
      })
    );
    return out;
  }, [teachers]);
  /** 새 학년도 미리 올리기: 담임 명단이 아직 올해 것이라 담임 권한은 주지 않는다(3월에 '권한 다시 맞추기') */
  const future = year > nowYear;
  const past = year < nowYear;
  const isTeacherMail = (m: string): boolean => !!teachers && teachers.some((t) => (t.email || '').toLowerCase() === m || (t.upn || '').toLowerCase() === m);

  // ---- 학생 상세
  const [detail, setDetail] = React.useState<{ name: string; list: IStudentDetail[]; warnings: string[] } | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [results, setResults] = React.useState<IImportResult[] | undefined>();
  const [warn, setWarn] = React.useState<string[]>([]);
  /** 반별 지금 파일 인원(0 = 없음, -1 = 못 엶, -2 = 읽기 오류) */
  const [existing, setExisting] = React.useState<{ [k: string]: number }>({});
  /** 지금 파일 인원을 확인하는 중(끝나기 전에는 저장을 막음: 줄어드는 반 경고가 빠지지 않게) */
  const [checking, setChecking] = React.useState(false);
  const pickSeq = React.useRef(0);
  const shrink = (g: { grade: number; cls: number; list: unknown[] }): number => {
    const n = existing[`${g.grade}-${g.cls}`];
    return n !== undefined && n > 0 && g.list.length < n ? n - g.list.length : 0;
  };
  /** 3~4월: 담임 명단을 새 학년도로 바꿨는지 꼭 확인 */
  const spring = [2, 3].indexOf(new Date().getMonth()) >= 0;
  const hrLine = (list: { grade: number; cls: number; emails: string[]; note?: string }[]): string =>
    list.map((c) => `${c.grade}-${c.cls} ${c.emails.join(', ') || '관리자만'}${c.note ? `(${c.note})` : ''}`).join(' / ');
  const detailInput = React.useRef<HTMLInputElement>(null);
  const clubInput = React.useRef<HTMLInputElement>(null);
  /** 권한 오류일 때만 사이트 소유자·동의 안내(다른 오류는 그대로) */
  const permHint = (e: unknown): string => {
    const t = friendlyError(e);
    const st = (e as { status?: number }).status;
    return st === 401 || st === 403 || /권한|access|denied|forbidden/i.test(t)
      ? `${t} 앱을 쓰는 계정이 이 사이트(팀) 소유자인지, Entra 앱에 SharePoint 위임 권한 AllSites.FullControl이 동의돼 있는지 확인해 주세요.`
      : t;
  };

  /** 반 담임 계정(담임 명단 이메일 → 같은 이름 규칙으로 계정 하나일 때만) */
  const homeroomMails = (grade: number, cls: number): { emails: string[]; note?: string } => {
    const hrs = data.homerooms.filter((h) => h.grade === grade && h.cls === cls);
    if (!hrs.length) return { emails: [], note: '담임 명단에 없는 반' };
    const out: string[] = [];
    const notes: string[] = [];
    const hom = appHomonyms(data);
    const names = appTeacherNames(data);
    for (const h of hrs) {
      if (h.teacherEmail) {
        const m = h.teacherEmail.trim().toLowerCase();
        // 오타·개인 메일로 학생 정보가 공유되지 않게 학교 선생님 계정 목록에 있는 주소만
        if (isTeacherMail(m)) out.push(m);
        else notes.push(`${h.teacherName}: 담임 이메일 ${h.teacherEmail}이 학교 선생님 계정 목록에 없음`);
        continue;
      }
      const r = teachers ? resolveTeacher(h.teacherName, undefined, { teachers, hom, names, homerooms: data.homerooms, links: homonymLinks(data.settings), allowShared: false }) : undefined;
      if (r && r.state === 'ok') out.push(r.list[0].email.toLowerCase());
      else notes.push(`${h.teacherName}: 계정을 정하지 못함(담임 명단에 이메일을 적어 주세요)`);
    }
    return { emails: out, note: notes.join(', ') || undefined };
  };
  const adminMails = (): string[] => {
    const me = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
    const list = effectiveAdmins(config, data.settings)
      .map((p) => (p.email || '').toLowerCase())
      .filter((m) => m.indexOf('@') > 0);
    if (me && list.indexOf(me) < 0) list.push(me);
    return list;
  };

  const pickDetail = async (f: File | undefined): Promise<void> => {
    if (!f) return;
    setMsg(undefined);
    setResults(undefined);
    try {
      const r = await parseDetailUpload(f.name, await f.arrayBuffer());
      if (!r.list.length) throw new Error('학생 줄을 하나도 읽지 못했습니다. 머리글(학년·반·번호·이름 또는 학번·이름)을 확인해 주세요.');
      const my = ++pickSeq.current;
      setDetail({ name: f.name, ...r });
      // 지금 저장된 반 파일 인원(일부 학생만 든 엑셀로 반 파일이 통째로 줄어드는 것을 미리 보이게)
      setExisting({});
      setChecking(true);
      const gs = splitByClass(r.list);
      try {
        for (const g of gs) {
          const k = `${g.grade}-${g.cls}`;
          const d = await readDetail(graph, data.settingsLoc, year, g.grade, g.cls).catch(() => undefined);
          // 그사이 다른 파일·학년도를 골랐으면 버림
          if (my !== pickSeq.current) return;
          setExisting((cur) => ({ ...cur, [k]: d === undefined ? -2 : d.state === 'ok' ? d.students.length : d.state === 'none' ? 0 : -1 }));
        }
      } finally {
        if (my === pickSeq.current) setChecking(false);
      }
    } catch (e) {
      pickSeq.current++;
      setChecking(false);
      setDetail(undefined);
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    }
  };
  const groups = detail ? splitByClass(detail.list) : [];
  const runImport = async (): Promise<void> => {
    if (!detail) return;
    const missing = future ? [] : groups.filter((g) => !homeroomMails(g.grade, g.cls).emails.length);
    const shrunk = groups.filter((g) => shrink(g) > 0);
    const q = `${year}학년도 학생 정보를 ${groups.length}개 반 파일로 저장합니다.\n${
      future
        ? '• 새 학년도 미리 올리기라 지금은 관리자만 볼 수 있습니다. 3월에 담임 명단을 새 학년도로 바꾼 뒤 \'담임 권한 다시 맞추기\'를 눌러 주세요.'
        : '• 반마다 그 반 담임 선생님께만 권한을 줍니다.'
    }\n• 같은 반 파일이 있으면 새 명단으로 바꿉니다. 상담 기록과 담임이 적은 전화·비고는 학번과 이름이 같은 학생에게 이어집니다.\n• 새 명단에 없는 학생 줄은 빠집니다(상담 기록은 남음).${
      missing.length ? `\n• 담임 계정을 모르는 반 ${missing.length}개는 관리자만 볼 수 있게 저장됩니다.` : ''
    }${shrunk.length ? `\n• 학생 수가 줄어드는 반: ${shrunk.map((g) => `${g.grade}-${g.cls}(${shrink(g)}명 빠짐)`).join(', ')}. 일부 학생만 든 엑셀이면 취소해 주세요.` : ''}${
      !future ? `\n• 받을 담임: ${hrLine(groups.map((g) => ({ grade: g.grade, cls: g.cls, ...homeroomMails(g.grade, g.cls) })))}` : ''
    }${!future && spring ? '\n• 3~4월입니다. 담임 명단이 새 학년도 것인지 확인해 주세요.' : ''}`;
    if (!(await ask(q, '저장하고 권한 주기'))) return;
    setBusy('학생 정보 폴더 권한을 맞추는 중...');
    setMsg(undefined);
    try {
      const { results: res, warnings } = await importDetails({
        graph,
        loc: data.settingsLoc,
        year,
        classes: groups.map((g) => {
          const hm = homeroomMails(g.grade, g.cls);
          // 공동 담임 중 일부만 계정을 찾은 반은 권한을 건드리지 않음(찾은 분만 남기고 다른 담임을 빼지 않게)
          return { ...g, homeroomEmails: future ? [] : hm.emails, keepGrant: !future && !!hm.note && hm.emails.length > 0 };
        }),
        adminEmails: adminMails(),
        domain,
        onStep: (i, n) => setBusy(`반 파일을 만드는 중... (${i}/${n})`)
      });
      setResults(res);
      setWarn(warnings);
      const bad = res.filter((x) => !x.ok);
      audit('admin', '우리 반 학생 정보 올리기', res.length - bad.length, detail.name);
      setMsg(
        bad.length
          ? { type: MessageBarType.warning, text: `${res.length - bad.length}개 반을 저장했고 ${bad.length}개 반은 실패했습니다. 아래 표를 확인해 주세요.` }
          : { type: MessageBarType.success, text: future ? `${res.length}개 반 학생 정보를 관리자만 보게 저장했습니다. 3월에 담임 권한을 맞춰 주세요.` : `${res.length}개 반 학생 정보를 저장하고 담임 권한을 맞췄습니다.` }
      );
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `학생 정보 폴더를 관리자만 보게 막지 못해 아무 파일도 만들지 않았습니다(개인정보 보호). ${permHint(e)}` });
    } finally {
      setBusy(undefined);
    }
  };
  const runRegrant = async (): Promise<void> => {
    const cls = past
      ? []
      : data.homerooms.map((h) => {
          const hm = homeroomMails(h.grade, h.cls);
          // 담임 계정을 정하지 못한 반은 권한을 건드리지 않는다(멀쩡한 담임 권한을 말없이 빼지 않게)
          // 공동 담임 중 한 분이라도 못 정하면 그 반은 그대로 둔다
          return { grade: h.grade, cls: h.cls, homeroomEmails: hm.emails, keep: !!hm.note, note: hm.note, emails: hm.emails };
        });
    const uniq = cls.filter((c, i) => cls.findIndex((x) => x.grade === c.grade && x.cls === c.cls) === i);
    const kept = uniq.filter((c) => c.keep);
    if (!past && !uniq.length) {
      setMsg({ type: MessageBarType.error, text: '담임 명단이 비어 있어 권한을 맞출 수 없습니다. ⚙️ 관리 › 파일·연결에서 명단 엑셀을 확인해 주세요.' });
      return;
    }
    const q = past
      ? `${year}학년도 학생 정보 파일을 모두 관리자만 보게 닫습니다.\n• 지난 학년도 담임 선생님은 더 이상 그 파일을 열 수 없습니다.`
      : `담임 명단대로 ${year}학년도 반 파일 권한을 다시 맞춥니다.\n• 바뀐 담임은 권한이 빠지고 새 담임에게 권한이 갑니다.\n• 담임 명단에 없는 반 파일은 관리자만 보게 됩니다.${
          future ? '\n• 담임 명단이 이미 새 학년도 것인지 확인해 주세요.' : ''
        }${spring ? '\n• 3~4월입니다. 담임 명단이 새 학년도 것인지 확인해 주세요.' : ''}${
          kept.length ? `\n• 담임 계정을 다 정하지 못한 반 ${kept.length}개는 권한을 그대로 둡니다: ${kept.map((c) => `${c.grade}-${c.cls}(${c.note})`).join(', ')}` : ''
        }\n• 받을 담임: ${hrLine(uniq.filter((c) => !c.keep))}`;
    if (!(await ask(q, past ? '모두 관리자만 보게 닫기' : '권한 다시 맞추기'))) return;
    setBusy('권한을 맞추는 중...');
    setMsg(undefined);
    try {
      const { results: res, warnings } = await regrantAll({ graph, loc: data.settingsLoc, year, classes: uniq, adminEmails: adminMails(), domain, closeOnly: past });
      setResults(res);
      setWarn(warnings);
      audit('admin', '우리 반 담임 권한 다시 맞추기', res.filter((x) => x.ok).length);
      setMsg({
        type: res.some((x) => !x.ok) || warnings.length || !res.length ? MessageBarType.warning : MessageBarType.success,
        text: past ? `${res.filter((x) => x.ok).length}개 반 파일을 관리자만 보게 닫았습니다.` : `${res.filter((x) => x.ok).length}개 반 권한을 맞췄습니다.`
      });
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: permHint(e) });
    } finally {
      setBusy(undefined);
    }
  };

  // ---- 동아리
  const [club, setClub] = React.useState<{ name: string; list: IClubRow[]; warnings: string[] } | undefined>();
  const [clubNow, setClubNow] = React.useState<number | undefined>();
  const [clubMsg, setClubMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  React.useEffect(() => {
    setClubNow(undefined);
    let alive = true;
    readClubs(graph, data.settingsLoc, year)
      .then((r) => alive && setClubNow(r ? r.list.length : 0))
      .catch(() => alive && setClubNow(-1));
    return () => {
      alive = false;
    };
  }, [year]);
  const pickClub = async (f: File | undefined): Promise<void> => {
    if (!f) return;
    setClubMsg(undefined);
    try {
      const r = await parseClubUpload(f.name, await f.arrayBuffer());
      if (!r.list.length) throw new Error('동아리 줄을 하나도 읽지 못했습니다. 머리글(학번·동아리명·지도 교사)을 확인해 주세요.');
      setClub({ name: f.name, ...r });
    } catch (e) {
      setClub(undefined);
      setClubMsg({ type: MessageBarType.error, text: friendlyError(e) });
    }
  };
  const saveClub = async (): Promise<void> => {
    if (!club) return;
    if (!(await ask(`${year}학년도 동아리 편성을 ${club.list.length}명 명단으로 바꿉니다.\n• 동아리 편성은 모든 선생님이 볼 수 있습니다.`, '동아리 편성 저장'))) return;
    setBusy('동아리 편성을 저장하는 중...');
    try {
      await saveClubs(graph, data.settingsLoc, year, club.list);
      audit('admin', '동아리 편성 올리기', club.list.length, club.name);
      setClubNow(club.list.length);
      setClub(undefined);
      setClubMsg({ type: MessageBarType.success, text: '동아리 편성을 저장했습니다.' });
    } catch (e) {
      setClubMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };
  const clubNames = club ? Array.from(new Set(club.list.map((c) => c.club))) : [];

  return (
    <div>
      {askEl}
      <fieldset disabled={!!busy} className={styles.filterRow} style={{ alignItems: 'center', border: 0, padding: 0, margin: 0 }}>
        <span className={styles.muted}>학년도:</span>
        <Segment
          items={[
            { key: nowYear, text: `${nowYear}학년도(지금)` },
            { key: nowYear + 1, text: `${nowYear + 1}학년도(새 학년도 미리)` },
            { key: nowYear - 1, text: `${nowYear - 1}학년도(지난 학년도)` }
          ]}
          value={year}
          onChange={(v) => {
            setYear(v);
            setDetail(undefined);
            setResults(undefined);
            setClub(undefined);
            setExisting({});
            pickSeq.current++;
            setChecking(false);
          }}
        />
      </fieldset>
      <div className={styles.section} style={{ padding: '8px 12px' }}>
        <b>준비할 것</b>
        <ul style={{ margin: '4px 0 0', paddingLeft: 20 }}>
          <li>이 화면을 쓰는 관리자 계정이 앱 설정 폴더가 있는 사이트(팀)의 소유자여야 권한을 바꿀 수 있습니다.</li>
          <li>Entra 앱에 SharePoint 위임 권한 AllSites.FullControl이 동의돼 있어야 합니다(시험 감독 알림 기능 때 동의한 것과 같음).</li>
          <li>학생 정보는 그 반 담임, 앱 관리자, 사이트 소유자 그룹(팀 소유자)만 볼 수 있습니다.</li>
        </ul>
        {isTestEnv() && <p className={styles.errText}>테스트 주소에서는 담임 선생님께 권한을 공유하는 단계가 실제로 실행되지 않습니다(결과 표에 &apos;테스트&apos;로 표시).</p>}
      </div>
      {teacherErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          선생님 계정 목록을 읽지 못해 담임 계정을 확인할 수 없습니다. {teacherErr} <Link onClick={loadTeachers}>다시 시도</Link>
        </MessageBar>
      )}
      {warn.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setWarn([])}>
          {warn.join(' ')}
        </MessageBar>
      )}
      <h3 className={styles.sectionTitle}>🔒 학생 상세 정보({year}학년도)</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        생년월일·학생 전화·보호자 전화가 든 엑셀을 올리면 반별 파일로 나눠 앱 설정 폴더의 &apos;우리 반/{year}학년도/학생 정보&apos;에 저장합니다. 이 폴더는 관리자만, 반 파일은 그
        반 담임 선생님만 더 볼 수 있게 권한을 바꿉니다. 머리글: 학년·반·번호·이름(또는 학번·이름), 계정, 생년월일, 학생 전화, 보호자 전화, 비고(없는 열은 비워 둠).
      </p>
      <div className={styles.filterRow}>
        {!past && (
          <>
            <input
              ref={detailInput}
              type="file"
              accept=".xlsx"
              style={{ display: 'none' }}
              onChange={(e) => pickDetail(e.target.files ? e.target.files[0] : undefined).then(() => (e.target.value = ''))}
            />
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => detailInput.current && detailInput.current.click()}>
              📂 학생 정보 엑셀 고르기
            </button>
          </>
        )}
        <button type="button" className={styles.folderBtn} disabled={!!busy || (!past && !teachers)} onClick={() => runRegrant()}>
          {past ? '🔒 지난 학년도 파일 모두 관리자만 보게 닫기' : '🔑 담임 권한 다시 맞추기'}
        </button>
      </div>
      {future && <p className={styles.muted}>새 학년도 미리 올리기는 관리자만 볼 수 있게 저장합니다. 3월에 담임 명단을 새 학년도로 바꾼 뒤 &apos;담임 권한 다시 맞추기&apos;를 눌러 주세요.</p>}
      {past && <p className={styles.muted}>지난 학년도 담임 선생님이 예전 반 학생 정보를 계속 열지 않도록 새 학년도가 시작되면 닫아 주세요.</p>}
      {!teachers && <Spinner size={SpinnerSize.small} label="선생님 계정을 찾는 중..." labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {detail && (
        <div className={styles.section}>
          <b>{detail.name}</b> — {detail.list.length}명, {groups.length}개 반
          {detail.warnings.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              {detail.warnings.join(' ')}
            </MessageBar>
          )}
          <div className={styles.tableWrap} style={{ marginTop: 6 }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>학생</th>
                  <th>지금 파일</th>
                  <th>생년월일 있음</th>
                  <th>전화 있음</th>
                  <th>권한 받을 담임</th>
                </tr>
              </thead>
              <tbody>
                {groups.map((g) => {
                  const hm = homeroomMails(g.grade, g.cls);
                  return (
                    <tr key={`${g.grade}-${g.cls}`}>
                      <td>
                        {g.grade}-{g.cls}
                      </td>
                      <td>{g.list.length}명</td>
                      <td>
                        {(() => {
                          const n = existing[`${g.grade}-${g.cls}`];
                          if (n === undefined) return <span className={styles.muted}>확인 중</span>;
                          if (n === 0) return <span className={styles.muted}>없음(새로 만듦)</span>;
                          if (n < 0) return <span className={styles.badText}>{n === -1 ? '열 권한 없음' : '읽기 오류'}</span>;
                          return shrink(g) ? <span className={styles.badText}>{n}명 → {shrink(g)}명 빠짐</span> : <span>{n}명</span>;
                        })()}
                      </td>
                      <td>{g.list.filter((s) => !!s.birth).length}명</td>
                      <td>{g.list.filter((s) => !!s.phone || !!s.parentPhone).length}명</td>
                      <td style={{ overflowWrap: 'anywhere' }}>
                        {future ? (
                          <span className={styles.muted}>관리자만(3월에 맞춤)</span>
                        ) : (
                          <>
                            {hm.emails.join(', ')}
                            {(hm.note || !hm.emails.length) && <div className={styles.badText}>{hm.note || '없음'}</div>}
                          </>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className={styles.row} style={{ marginTop: 8 }}>
            <PrimaryButton text={busy || (checking ? '지금 파일 확인하는 중...' : '💾 반별로 저장하고 권한 주기')} disabled={!!busy || !teachers || checking} onClick={() => runImport()} />
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => setDetail(undefined)}>
              취소
            </button>
          </div>
        </div>
      )}
      {busy && !detail && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start' } }} />}
      {results && (
        <div className={styles.tableWrap} style={{ marginTop: 8 }}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>반</th>
                <th>결과</th>
                <th>권한 받은 담임</th>
              </tr>
            </thead>
            <tbody>
              {results.map((r, i) => (
                <tr key={`${r.grade}-${r.cls}-${i}`}>
                  <td>
                    {r.grade}-{r.cls}
                  </td>
                  <td>
                    {r.ok ? (
                      <span className={styles.okText}>{r.saved ? `✅ 저장 ${r.count}명` : '✅ 권한 맞춤'}</span>
                    ) : r.untouched ? (
                      <span className={styles.muted}>⏸ {r.error}</span>
                    ) : (
                      <span className={styles.badText}>❌ {r.error}</span>
                    )}
                    {!!r.renamed && <div className={styles.muted}>같은 학번인데 이름이 바뀐 학생 {r.renamed}명은 예전 전화·비고·상담 기록을 이어 보여 주지 않습니다(기록은 파일에 남음).</div>}
                    {!!r.dropped && <div className={styles.muted}>예전 파일에만 있던 학생 {r.dropped}명은 빠졌습니다(상담 기록은 남음).</div>}
                    {r.skipped && <div className={styles.errText}>학교 계정이 아니라 권한을 주지 않음: {r.skipped.join(', ')}</div>}
                  </td>
                  <td style={{ overflowWrap: 'anywhere' }}>
                    {r.granted.join(', ') || <span className={styles.muted}>관리자만</span>}
                    {r.granted.length > 0 && isTestEnv() && <span className={styles.muted}> (테스트: 실제 공유 안 함)</span>}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>
        🎨 동아리 편성({year}학년도)
      </h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        지금 저장된 동아리 편성: {clubNow === undefined ? '확인 중' : clubNow < 0 ? '읽지 못함' : clubNow ? `${clubNow}명` : '없음'}. 머리글: 학번·이름·동아리명·지도 교사·지도 교사 이메일(지도 교사가 둘이면
        &apos;김영수, 이민지&apos;처럼 쉼표, 이메일도 같은 순서). 전출·전학 알림(동아리 선생님께도 감)과 수강·선생님 화면에 쓰입니다.
      </p>
      <input ref={clubInput} type="file" accept=".xlsx" style={{ display: 'none' }} onChange={(e) => pickClub(e.target.files ? e.target.files[0] : undefined).then(() => (e.target.value = ''))} />
      <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => clubInput.current && clubInput.current.click()}>
        📂 동아리 편성 엑셀 고르기
      </button>
      {clubMsg && (
        <MessageBar messageBarType={clubMsg.type} isMultiline onDismiss={() => setClubMsg(undefined)}>
          {clubMsg.text}
        </MessageBar>
      )}
      {club && (
        <div className={styles.section}>
          <b>{club.name}</b> — 학생 {club.list.length}명, 동아리 {clubNames.length}개
          {club.warnings.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              {club.warnings.join(' ')}
            </MessageBar>
          )}
          <p className={styles.muted}>
            {clubNames
              .slice(0, 30)
              .map((n) => {
                const t = club.list.find((c) => c.club === n)!.teachers.map((x) => x.name).join(', ');
                return `${n}${t ? `(${t})` : ''}`;
              })
              .join(' · ')}
            {clubNames.length > 30 ? ` 외 ${clubNames.length - 30}개` : ''}
          </p>
          <div className={styles.row}>
            <PrimaryButton text="💾 동아리 편성 저장" disabled={!!busy} onClick={() => saveClub()} />
            <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => setClub(undefined)}>
              취소
            </button>
          </div>
        </div>
      )}
    </div>
  );
}
