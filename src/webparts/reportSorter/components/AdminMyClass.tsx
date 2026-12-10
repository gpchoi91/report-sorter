import * as React from 'react';
import { MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { currentSchoolYear } from '../services/classify';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { rosterYearOf } from '../services/myClass';
import { historyOf } from '../services/newYearApply';
import { unrestrictDetails } from '../services/myClassStore';
import { Segment } from './LookupView';
import { loadSchedule } from '../services/scheduleSource';
import { AdminPasswordAu } from './AdminPasswordAu';
import { AdminMidYear } from './AdminMidYear';

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기(1.65.0 → 1.77.0).
 * 1.77.0 사용자: 전입생 등 몇 명만 올려도 다른 학생이 빠지지 않게 → 학생 정보·수강·동아리를 한 파일로 올려 그 학생만 합친다(AdminMidYear).
 * 수업·시간표·명단을 통째로 바꾸는 것(2학기 등)은 새 학년도 바꾸기 화면으로 보낸다.
 */
export function AdminMyClass(props: { data: IAppData; graph: Graph; config: IAppConfig; onGoSwap?: (year: number) => void; onSettings?: (s: IAppSettings) => void }): React.ReactElement {
  const { data, graph } = props;
  // 2월(학년도 바뀌기 전)에 새 학년도 자료를 미리 올릴 수 있게 학년도를 고른다
  const nowYear = currentSchoolYear();

  // 기본값은 담임 화면과 같은 '명단 학년도'(2월에 새 학년도로 미리 바꿨으면 새 학년도)
  const [year, setYear] = React.useState(() => rosterYearOf(historyOf(data.settings), nowYear).year);
  const past = year < nowYear;
  const [ask, askEl] = useConfirm();
  const [busy, setBusy] = React.useState<string | undefined>();
  /** 학생 몇 명만 올리기가 저장하는 중(학년도를 바꾸지 못하게) */
  const [midBusy, setMidBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const rosterYear = rosterYearOf(historyOf(data.settings), nowYear).year;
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

  return (
    <div>
      {askEl}
      <fieldset disabled={!!busy || midBusy} className={styles.filterRow} style={{ alignItems: 'center', border: 0, padding: 0, margin: 0 }}>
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
            setMsg(undefined);
          }}
        />
      </fieldset>
      <h3 className={styles.sectionTitle}>👤 학생 몇 명만 올리기(학생 정보·수강·동아리)</h3>
      {past ? (
        <p className={styles.muted}>지난 학년도 자료는 바꾸지 않습니다.</p>
      ) : (
        <AdminMidYear data={data} graph={graph} config={props.config} year={year} rosterYear={rosterYear} onSettings={props.onSettings} onBusy={setMidBusy} />
      )}

      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>📚 수업·시간표·명단 통째로 바꾸기</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        2학기처럼 여러 학생의 수업이 한꺼번에 바뀌거나 시간표·담임이 바뀌면, 보관본을 남기고 되돌릴 수 있는 바꾸기 화면에서 파일을 통째로 바꿉니다. 바뀐 파일만 올리면 그 자료만 바뀝니다. 2·3학년 선택 과목을 통째로 바꿀 때는 이동반 편성과 나이스 학생편성현황 두 파일을 함께 올립니다. 몇 명만 바뀌면 위에서 그 학생만 올립니다.
      </p>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>자료</th>
              <th>우리 반에서 쓰는 곳</th>
              <th>지금 올라가 있는 자료</th>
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
        {past ? '지난 학년도 자료는 바꾸지 않습니다. ' : ''}빈 양식(이동반 편성·학생편성현황·시간표·담임·학생 명단)은 바꾸기 화면의 &apos;📥 빈 양식 받기&apos;에 있습니다. 반 학생 목록(전입·전출)은 학적변동 엑셀에 적으면 우리 반에 자동으로 반영되고, 그 학생의 생년월일·수강·동아리는 위에서 그 학생만 올립니다.
      </p>

      <div className={styles.filterRow} style={{ marginTop: 16 }}>
        <button type="button" className={styles.folderBtn} disabled={!!busy} onClick={() => runUnrestrict()}>
          🔓 예전 반별 권한 풀기
        </button>
      </div>
      <p className={styles.muted}>예전 방식으로 올린 반 학생 정보 파일이 담임·관리자만 보게 막혀 있으면, 다른 선생님도 볼 수 있게 열어 줍니다. 한 번만 누르면 됩니다.</p>
      {msg && (
        <MessageBar messageBarType={msg.type} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>
        🔑 담임 비밀번호 권한
      </h3>
      <AdminPasswordAu data={data} graph={graph} />
    </div>
  );
}
