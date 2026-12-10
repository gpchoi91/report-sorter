import * as React from 'react';
import { MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { currentSchoolYear } from '../services/classify';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { IClubRow, IStudentDetail, rosterYearOf, splitByClass } from '../services/myClass';
import { historyOf } from '../services/newYearApply';
import { IImportResult, importDetails, parseClubUpload, parseDetailUpload, readClubs, readDetail, saveClubs, unrestrictDetails } from '../services/myClassStore';
import { Segment } from './LookupView';
import { RefreshTemplateKind, REFRESH_LABEL, buildRefreshTemplate, refreshTemplateFileName } from '../services/newYearTemplate';
import { saveBlob, XLSX_TYPE } from '../services/download';
import { loadSchedule } from '../services/scheduleSource';
import { AdminPasswordAu } from './AdminPasswordAu';

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 우리 반 학생 정보(1.65.0, 1.70.0에 옮김): 학생 상세 정보(반별 파일)와 동아리 편성 올리기. 1.70.0부터 반별 권한을 걸지 않음(사용자 결정: 교직원끼리 봐도 됨).
 * 새 학년도 바꾸기 기능도 같은 파일 모양(services/myClass.ts)으로 쓴다.
 */
export function AdminMyClass(props: { data: IAppData; graph: Graph; config: IAppConfig; onGoSwap?: (year: number) => void }): React.ReactElement {
  const { data, graph } = props;
  // 2월(학년도 바뀌기 전)에 새 학년도 자료를 미리 올릴 수 있게 학년도를 고른다
  const nowYear = currentSchoolYear();

  // 기본값은 담임 화면과 같은 '명단 학년도'(2월에 새 학년도로 미리 바꿨으면 새 학년도)
  const [year, setYear] = React.useState(() => rosterYearOf(historyOf(data.settings), nowYear).year);
  const past = year < nowYear;
  const [ask, askEl] = useConfirm();
  // ---- 학생 상세
  const [detail, setDetail] = React.useState<{ name: string; list: IStudentDetail[]; warnings: string[] } | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const [results, setResults] = React.useState<IImportResult[] | undefined>();
  /** 반별 지금 파일 인원(0 = 없음, -1 = 못 엶, -2 = 읽기 오류) */
  const [existing, setExisting] = React.useState<{ [k: string]: number }>({});
  /** 지금 파일 인원을 확인하는 중(끝나기 전에는 저장을 막음: 줄어드는 반 경고가 빠지지 않게) */
  const [checking, setChecking] = React.useState(false);
  const pickSeq = React.useRef(0);
  const shrink = (g: { grade: number; cls: number; list: unknown[] }): number => {
    const n = existing[`${g.grade}-${g.cls}`];
    return n !== undefined && n > 0 && g.list.length < n ? n - g.list.length : 0;
  };
  const detailInput = React.useRef<HTMLInputElement>(null);
  const clubInput = React.useRef<HTMLInputElement>(null);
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
    const shrunk = groups.filter((g) => shrink(g) > 0);
    const q = `${year}학년도 학생 정보를 ${groups.length}개 반 파일로 저장합니다.\n• 같은 반 파일이 있으면 새 명단으로 바꿉니다. 상담 기록과 담임이 적은 전화·비고·명단 상태는 학번과 이름이 같은 학생에게 이어집니다.\n• 새 명단에 없는 학생 줄은 빠집니다(상담 기록은 남음).${
      shrunk.length ? `\n• 학생 수가 줄어드는 반: ${shrunk.map((g) => `${g.grade}-${g.cls}(${shrink(g)}명 빠짐)`).join(', ')}. 일부 학생만 든 엑셀이면 취소해 주세요.` : ''
    }`;
    if (!(await ask(q, '반별로 저장하기'))) return;
    setBusy('반 파일을 만드는 중...');
    setMsg(undefined);
    try {
      const { results: res } = await importDetails({
        graph,
        loc: data.settingsLoc,
        year,
        classes: groups,
        onStep: (i, n) => setBusy(`반 파일을 만드는 중... (${i}/${n})`)
      });
      setResults(res);
      const bad = res.filter((x) => !x.ok);
      audit('admin', '우리 반 학생 정보 올리기', res.length - bad.length, detail.name);
      setMsg(
        bad.length
          ? { type: MessageBarType.warning, text: `${res.length - bad.length}개 반을 저장했고 ${bad.length}개 반은 실패했습니다. 아래 표를 확인해 주세요.` }
          : { type: MessageBarType.success, text: `${res.length}개 반 학생 정보를 저장했습니다.` }
      );
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };
  /** 1.65~1.69에 걸어 둔 반별 권한(관리자·담임만)을 풀어 앱 설정 폴더 권한을 따르게 */
  const runUnrestrict = async (): Promise<void> => {
    if (!(await ask(`${year}학년도 학생 정보 폴더에 예전에 걸어 둔 반별 권한을 풉니다.\n• 앱 설정 폴더와 같은 권한이 되어 선생님들이 볼 수 있습니다.\n• 막혀 있던 것이 없으면 아무것도 바꾸지 않습니다.`, '권한 풀기'))) return;
    setBusy('권한을 푸는 중...');
    setMsg(undefined);
    try {
      const r = await unrestrictDetails(graph, data.settingsLoc, year);
      audit('admin', '우리 반 학생 정보 권한 풀기', r.reset);
      setMsg({
        type: MessageBarType.success,
        text: !r.folder ? `${year}학년도 학생 정보 폴더가 아직 없습니다.` : r.reset ? `폴더·파일 ${r.reset}개의 반별 권한을 풀었습니다.` : '막혀 있던 폴더·파일이 없습니다.'
      });
    } catch (e) {
      const t = friendlyError(e);
      const st = (e as { status?: number }).status;
      setMsg({
        type: MessageBarType.error,
        text: st === 401 || st === 403 ? `${t} 권한을 바꾸려면 사이트(팀) 소유자 계정과 SharePoint 위임 권한 AllSites.FullControl이 필요합니다.` : t
      });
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

  // ---- 우리 반이 쓰는 자료 한눈에(1.73.0 사용자: 학생 정보 말고 선택 과목 수강 등 필요한 자료도 학기 중에 다시 올릴 수 있게)
  const [sched, setSched] = React.useState<{ teachers: number; classes: number } | string | undefined>();
  React.useEffect(() => {
    let alive = true;
    loadSchedule(graph, props.config, data)
      .then((r) => alive && setSched({ teachers: r.teacher ? r.teacher.rows.length : 0, classes: r.cls ? r.cls.rows.length : 0 }))
      .catch((e) => alive && setSched(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, []);
  const tt = data.timetable;
  const ttGrades = tt ? Array.from(new Set(tt.courses.map((c) => c.grade).filter((g) => !!g))).sort() : [];
  const swapRows: { name: string; use: string; now: React.ReactNode }[] = [
    {
      name: '선택 과목 수강(이동반 편성 + 나이스 학생편성현황)',
      use: '학생별 수강 과목·수업 선생님, 출결·전출 알림 받는 선생님',
      now: tt ? (
        <span>
          {[tt.year ? `${tt.year}학년도${tt.semester ? ` ${tt.semester}학기` : ''}` : '', `수업 ${tt.courses.length}개`, `학생 ${tt.students.length}명`, ttGrades.length ? `${ttGrades.join('·')}학년` : '']
            .filter((x) => !!x)
            .join(' · ')}
        </span>
      ) : (
        <span className={styles.badText}>읽지 못함 {data.timetableError || ''}</span>
      )
    },
    {
      name: '반별 시간표(시간표 파일)',
      use: '우리 반 시간표, 교시별 수업 선생님',
      now:
        sched === undefined ? (
          <span className={styles.muted}>확인 중</span>
        ) : typeof sched === 'string' ? (
          <span className={styles.badText}>읽지 못함 {sched}</span>
        ) : (
          <span>
            선생님 {sched.teachers}명 · 학급 {sched.classes}개
          </span>
        )
    },
    {
      name: '담임 명단',
      use: '누가 어느 반 담임인지(우리 반 화면을 여는 사람)',
      now: data.rosterError ? <span className={styles.badText}>읽지 못함</span> : <span>{data.homerooms.length}개 반</span>
    },
    {
      name: '학생 명단·계정',
      use: '반별 학생 목록·학생 계정(채팅)',
      now: data.rosterError ? <span className={styles.badText}>읽지 못함</span> : <span>학생 {data.students.length}명</span>
    }
  ];

  // ---- 빈 양식(1.72.1 사용자 요청)
  const [tplBusy, setTplBusy] = React.useState<RefreshTemplateKind | undefined>();
  const [tplMsg, setTplMsg] = React.useState<{ kind: RefreshTemplateKind; type: MessageBarType; text: string } | undefined>();
  const downloadTemplate = async (kind: RefreshTemplateKind): Promise<void> => {
    setTplMsg(undefined);
    setTplBusy(kind);
    try {
      const name = refreshTemplateFileName(kind, year);
      saveBlob(new Blob([await buildRefreshTemplate(kind, year)], { type: XLSX_TYPE }), name);
      setTplMsg({ kind, type: MessageBarType.success, text: `내려받기 폴더에 '${name}' 파일이 생겼습니다. 적는 방법은 파일 안 '작성 방법' 시트에 있습니다.` });
    } catch (e) {
      setTplMsg({ kind, type: MessageBarType.error, text: `양식을 만들지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setTplBusy(undefined);
    }
  };
  const tplButton = (kind: RefreshTemplateKind): React.ReactElement => (
    <button type="button" className={styles.folderBtn} disabled={!!busy || !!tplBusy} aria-label={`${year}학년도 ${REFRESH_LABEL[kind]} 빈 양식 내려받기`} onClick={() => downloadTemplate(kind).catch(() => undefined)}>
      {tplBusy === kind ? '만드는 중…' : '📥 빈 양식 받기'}
    </button>
  );
  const tplNote = (kind: RefreshTemplateKind): React.ReactElement | undefined =>
    tplMsg && tplMsg.kind === kind ? (
      <MessageBar messageBarType={tplMsg.type} isMultiline onDismiss={() => setTplMsg(undefined)} styles={{ root: { marginTop: 6 }, text: { wordBreak: 'keep-all' } }}>
        {tplMsg.text}
      </MessageBar>
    ) : undefined;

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
            setTplMsg(undefined);
            pickSeq.current++;
            setChecking(false);
          }}
        />
      </fieldset>
      <h3 className={styles.sectionTitle}>📚 수업·시간표·명단</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        우리 반 화면은 아래 자료도 씁니다. 이 자료는 학교 명단·시간표 엑셀 자체를 바꾸므로, 보관본을 남기고 되돌릴 수 있는 바꾸기 화면에서 바꿉니다. 바뀐 파일만 올리면 그 자료만 바뀝니다. 2·3학년 선택 과목이 바뀌면(예: 2학기) 이동반 편성과 나이스 학생편성현황 두 파일을 함께 올립니다.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>자료</th>
              <th>우리 반에서 쓰는 곳</th>
              <th>지금</th>
            </tr>
          </thead>
          <tbody>
            {swapRows.map((r) => (
              <tr key={r.name}>
                <td>{r.name}</td>
                <td>{r.use}</td>
                <td>{r.now}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {props.onGoSwap && (
        <div className={styles.row} style={{ marginTop: 8 }}>
          <PrimaryButton text={`📚 ${year}학년도 수업·시간표·명단 바꾸러 가기`} disabled={!!busy || past} onClick={() => props.onGoSwap!(year)} />
        </div>
      )}
      <p className={styles.muted}>
        {past ? '지난 학년도 자료는 바꾸지 않습니다. ' : ''}빈 양식(이동반 편성·학생편성현황·시간표·담임·학생 명단)은 바꾸기 화면의 &apos;📥 빈 양식 받기&apos;에 있습니다. 전입·전출 학생은 학적변동 엑셀에 적으면 우리 반에 자동으로 반영되므로 따로 올리지 않습니다.
      </p>

      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>👥 학생 상세 정보({year}학년도)</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        생년월일·학생 전화·보호자 전화가 든 엑셀을 올리면 반별 파일로 나눠 앱 설정 폴더의 &apos;우리 반/{year}학년도/학생 정보&apos;에 저장합니다. 학기 중 전입생이 오거나 정보가
        바뀌면 여기서 다시 올리면 됩니다(담임이 적은 전화·비고·상담 기록은 이어짐). 머리글: 학년·반·번호·이름(또는 학번·이름), 계정, 생년월일, 학생 전화, 보호자 전화, 비고(없는 열은 비워 둠).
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
        {tplButton('detail')}
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => runUnrestrict()}>
          🔓 예전 반별 권한 풀기
        </button>
      </div>
      {tplNote('detail')}
      <p className={styles.muted}>1.69 이전에 학생 정보를 올렸다면 반 파일이 담임·관리자만 보게 막혀 있습니다. 한 번 눌러 풀어 주세요.</p>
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
                </tr>
              </thead>
              <tbody>
                {groups.map((g) => {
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
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div className={styles.row} style={{ marginTop: 8 }}>
            <PrimaryButton text={busy || (checking ? '지금 파일 확인하는 중...' : '💾 반별로 저장하기')} disabled={!!busy || checking} onClick={() => runImport()} />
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
                      <span className={styles.okText}>✅ 저장 {r.count}명</span>
                    ) : (
                      <span className={styles.badText}>❌ {r.error}</span>
                    )}
                    {!!r.renamed && <div className={styles.muted}>같은 학번인데 이름이 바뀐 학생 {r.renamed}명은 예전 전화·비고·상담 기록을 이어 보여 주지 않습니다(기록은 파일에 남음).</div>}
                    {!!r.dropped && <div className={styles.muted}>예전 파일에만 있던 학생 {r.dropped}명은 빠졌습니다(상담 기록은 남음).</div>}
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
      <div className={styles.filterRow}>
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => clubInput.current && clubInput.current.click()}>
          📂 동아리 편성 엑셀 고르기
        </button>
        {tplButton('club')}
      </div>
      {tplNote('club')}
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
      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>
        🔑 담임 비밀번호 권한
      </h3>
      <AdminPasswordAu data={data} graph={graph} />
    </div>
  );
}
