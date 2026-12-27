import * as React from 'react';
import { MessageBar, MessageBarType, PrimaryButton } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useStay } from './useStay';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, trustedSettingsNow } from '../services/config';
import { appGrantStore, classLockNote, classViewers, lockAllClassFiles, rolesNotReady } from '../services/classFileLock';
import { loadTeacherList, mailLabeler, teacherSource } from '../services/teachers';
import { Graph, friendlyError } from '../services/graph';
import { currentSchoolYear } from '../services/classify';
import { rosterFileYearFor, rosterSwitchedFor, rosterYearFor } from '../services/clubRoster';
import { rosterRecordYearOf, rosterSheetYearOf } from '../services/myClass';
import { Segment } from './LookupView';
import { loadSchedule } from '../services/scheduleSource';
import { AdminPasswordAu } from './AdminPasswordAu';
import { AdminMidYear } from './AdminMidYear';

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기(1.65.0 → 1.77.0).
 * 1.77.0 사용자: 전입생 등 몇 명만 올려도 다른 학생이 빠지지 않게 → 학생 정보·수강·동아리를 한 파일로 올려 그 학생만 합친다(AdminMidYear).
 * 수업·시간표·명단을 통째로 바꾸는 것(2학기 등)은 새 학년도 바꾸기 화면으로 보낸다.
 */
/** 이번에 연 앱에서 학생 정보 파일 권한을 맞춘 때(명단 학년도별). 몇 분 안에 다시 열면 다시 돌지 않는다 */
const classLockAt: { [year: number]: number } = {};
const CLASS_LOCK_GAP = 10 * 60 * 1000;

/**
 * 담임 명단으로 반 파일 권한을 맞춰도 되는지(R2C-3). 명단을 못 읽었거나 비었거나 아직 지난 학년도 명단이면 undefined(명단 학년도 파일은 건드리지 않음)
 */
export function classLockViewers(
  data: Pick<IAppData, 'homerooms' | 'rosterError'>,
  rosterStale: boolean,
  teachers: { name: string; email: string }[] | undefined
): ((grade: number, cls: number) => string[] | undefined) | undefined {
  if (data.rosterError || !data.homerooms.length || rosterStale) return undefined;
  return (g, c) => classViewers(data.homerooms, teachers, g, c);
}

/**
 * 관리자가 이 화면을 열면 반별 학생 정보 파일을 맞춘다(R1C-7, 사이트 소유자만 됨):
 * 명단 학년도는 그 반 담임·관리자, 다른 학년도(지난·미리 올린 새 학년도)는 관리자만(R2F-5).
 * 권한 명단을 믿을 수 없으면 돌지 않고 안내만(R2F-1). 학생 정보를 올린 뒤(again 바뀜)에도 다시 맞춘다(새로 생긴 반 파일)
 */
function useClassFileLock(p: { data: IAppData; graph: Graph; config: IAppConfig }, year: number, rosterStale: boolean, again: number): { ok: boolean; text: string; detail?: string } | undefined {
  const [note, setNote] = React.useState<{ ok: boolean; text: string; detail?: string } | undefined>();
  /** 지난 학년도 명단인 것을 확실히 앎(sure) / 그럴 수도 있음(maybe, 짐작) */
  const old = !rosterStale ? undefined : rosterYearFor(p.data).guess ? 'maybe' : 'sure';
  React.useEffect(() => {
    const now = trustedSettingsNow();
    if (!p.graph.canAskScopes || !now) return undefined;
    const wait = rolesNotReady();
    if (wait) {
      setNote({ ok: false, text: wait });
      return undefined;
    }
    if (!again && classLockAt[year] && Date.now() - classLockAt[year] < CLASS_LOCK_GAP) return undefined;
    classLockAt[year] = Date.now();
    let alive = true;
    const run = async (): Promise<void> => {
      // 담임 명단에 메일이 없는 반은 선생님 목록에서 이름이 한 분만 맞을 때 그 메일로
      const needNames = p.data.homerooms.some((h) => !(h.teacherEmail || '').trim());
      const teachers = needNames
        ? await loadTeacherList(p.graph, teacherSource(p.config, p.data.settings, DEFAULT_CONFIG.teacherGroupMail), p.data.me.userPrincipalName || p.data.me.mail || '').catch(() => undefined)
        : [];
      const r = await lockAllClassFiles(
        { call: (m, path, b) => p.graph.call(m, path, b), sp: (u, m, path, b) => p.graph.sp(u, m, path, b) },
        p.data.settingsLoc,
        year,
        now.admins,
        classLockViewers(p.data, rosterStale, teachers),
        appGrantStore(p.graph, p.data.settingsLoc),
        // 2월에 명단을 미리 바꿨을 때만 아직 끝나지 않은 지금 학년도 파일을 건드리지 않는다. 명단이 지난 학년도인 3월의 새 학년도 파일은
        // 담임이 아직 읽지 않으므로 관리자만 열게 잠근다(R2F-2: 새 학년도 학생 정보를 미리 올리면 잠기지 않았음)
        old === 'sure' ? undefined : currentSchoolYear()
      );
      if (old) r.oldRoster = old;
      if (!r.ok) delete classLockAt[year];
      // '반별로 남은 분'은 메일만 적혀 있어 선생님 목록으로 이름을 찾는다(R8U-5: 담임과 함께 확인하기 쉽게, 모르면 메일)
      const left = !!(r.keptBy && Object.keys(r.keptBy).length) || !!(r.heldBy && Object.keys(r.heldBy).length);
      const named =
        left && !(teachers && teachers.length)
          ? await loadTeacherList(p.graph, teacherSource(p.config, p.data.settings, DEFAULT_CONFIG.teacherGroupMail), p.data.me.userPrincipalName || p.data.me.mail || '').catch(() => undefined)
          : teachers;
      const who = mailLabeler(
        ((named || []) as { name?: string; email?: string; upn?: string }[]).concat(p.data.homerooms.map((h) => ({ name: h.teacherName, email: h.teacherEmail })))
      );
      if (alive) setNote(classLockNote(r, who));
    };
    run().catch(() => {
      delete classLockAt[year];
    });
    return () => {
      alive = false;
    };
  }, [year, again]);
  return note;
}

/**
 * 지난 학년도 반 파일은 관리자만 본다(R2F-5). 3월에 지난해 담임이 이어 봐야 할 때 할 일(R3F-15).
 * 손으로 넣은 분은 앱 권한 기록에 없어 앱이 빼지 않는다(R2C-4, '앱이 넣지 않은 사람'으로 알림)
 */
export const PAST_CLASS_FILES_NOTE =
  "지난 학년도 학생 정보 파일(생년월일·전화·상담 기록)은 명단 학년도가 바뀌면 관리자만 열 수 있습니다. 지난해 담임이 이어 봐야 하면 관리자가 필요한 파일을 내려받아 전해 주거나, '우리 반' 폴더의 그 파일에 SharePoint '액세스 관리'에서 그 선생님께 직접 권한을 주세요(앱이 넣지 않은 분이라 앱은 빼지 않고 '앱이 넣지 않은 사람'으로 알리기만 합니다).";

export function AdminMyClass(props: { data: IAppData; graph: Graph; config: IAppConfig; onGoSwap?: (year: number) => void; onSettings?: (s: IAppSettings) => void }): React.ReactElement {
  const { data, graph } = props;
  // 2월(학년도 바뀌기 전)에 새 학년도 자료를 미리 올릴 수 있게 학년도를 고른다
  const nowYear = currentSchoolYear();

  // 기본값은 담임 화면과 같은 '명단 학년도'(2월에 새 학년도로 미리 바꿨으면 새 학년도)
  const [year, setYear] = React.useState(() => rosterFileYearFor(data).year);
  const past = year < nowYear;
  const [stay, stayEl] = useStay();
  /** 학생 몇 명만 올리기가 저장하는 중(학년도를 바꾸지 못하게) */
  const [midBusy, setMidBusy] = React.useState(false);
  // 앱을 열 때 읽은 명단의 학년도(담임 화면과 같음)
  const ry = rosterYearFor(data);
  const rosterStale = rosterSheetYearOf(ry) !== ry.year ? rosterSheetYearOf(ry) : undefined;
  // 올리기는 지금 파일에 넣으므로 이 창에서 방금 바꾼 것까지 본 학년도로
  const fileRy = rosterFileYearFor(data);
  const rosterYear = fileRy.year;
  // 학년도는 바뀌었는데 '학생' 시트가 아직 지난 학년도 명단이면(3월에 명단을 바꾸기 전) 센스쿨 계정 올리기를 막거나 확인받는다(검토 8회차 I1)
  const fileStale = rosterSheetYearOf(fileRy) !== fileRy.year ? rosterSheetYearOf(fileRy) : undefined;
  // 학생 몇 명만 올리기를 마치면(새 반 파일이 생겼을 수 있음) 파일 권한을 다시 맞춘다(R2F-5)
  const [uploads, setUploads] = React.useState(0);
  const wasBusy = React.useRef(false);
  const onMidBusy = React.useCallback((b: boolean) => {
    setMidBusy(b);
    if (wasBusy.current && !b) setUploads((n) => n + 1);
    wasBusy.current = b;
  }, []);
  // 담임 화면이 읽는 학년도와 같게: 명단이 아직 지난 학년도 것이면 그 학년도 파일을 관리자만 열게 잠그지 않는다(담임이 아직 씀)
  const lockNote = useClassFileLock(props, rosterRecordYearOf(ry), rosterStale !== undefined, uploads);
  const [lockHidden, setLockHidden] = React.useState(false);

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
      name: '선택 과목 수강(담당 수업 + 수강)',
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
      {lockNote && !lockHidden && (
        <MessageBar messageBarType={lockNote.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setLockHidden(true)} styles={{ root: { marginBottom: 8 } }}>
          {lockNote.text}
          {lockNote.detail && (
            // 반 파일마다 남은 분(누가 어느 반 파일에 남았는지 관리자가 가릴 수 있게, R6F-3)
            <details>
              <summary>반별로 남은 분</summary>
              <span className={styles.muted} style={{ whiteSpace: 'pre-line' }}>
                {lockNote.detail}
              </span>
            </details>
          )}
        </MessageBar>
      )}
      {stayEl}
      <fieldset disabled={midBusy} className={styles.filterRow} style={{ alignItems: 'center', border: 0, padding: 0, margin: 0 }}>
        <span className={styles.muted}>학년도:</span>
        <Segment
          items={[
            { key: nowYear, text: `${nowYear}학년도(지금)` },
            { key: nowYear + 1, text: `${nowYear + 1}학년도(새 학년도 미리)` },
            { key: nowYear - 1, text: `${nowYear - 1}학년도(지난 학년도)` }
          ]}
          value={year}
          onChange={(v) => v !== year && stay(() => setYear(v))}
        />
      </fieldset>
      <h3 className={styles.sectionTitle}>👤 학생 몇 명만 올리기(학생 정보·수강·동아리)</h3>
      {past ? (
        <>
          <p className={styles.muted}>지난 학년도 자료는 바꾸지 않습니다.</p>
          <p className={styles.muted}>🔒 {PAST_CLASS_FILES_NOTE}</p>
        </>
      ) : (
        <AdminMidYear data={data} graph={graph} config={props.config} year={year} rosterYear={rosterYear} rosterStale={fileStale} rosterGuess={!!fileRy.guess} rosterSwitched={rosterSwitchedFor(data, rosterYear)} onSettings={props.onSettings} onBusy={onMidBusy} />
      )}

      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>📚 수업·시간표·명단 통째로 바꾸기</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        2학기처럼 여러 학생의 수업이 한꺼번에 바뀌거나 시간표·담임이 바뀌면, 보관본을 남기고 되돌릴 수 있는 바꾸기 화면에서 파일을 통째로 바꿉니다. 바뀐 파일만 올리면 그 자료만 바뀝니다. 2·3학년 선택 과목을 통째로 바꿀 때는 담당 수업과 나이스 학생편성현황(수강) 두 파일을 함께 올립니다. 몇 명만 바뀌면 위에서 그 학생만 올립니다.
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
          <PrimaryButton text={`📚 ${year}학년도 수업·시간표·명단 바꾸러 가기`} disabled={past} onClick={() => props.onGoSwap!(year)} />
        </div>
      )}
      <p className={styles.muted}>
        {past ? '지난 학년도 자료는 바꾸지 않습니다. ' : ''}빈 양식(담당 수업·수강·시간표·반·담임·학생)은 바꾸기 화면의 &apos;📥 빈 양식 받기&apos;에 있습니다. 반 학생 목록(전입·전출)은 학적변동 엑셀에 적으면 우리 반에 자동으로 반영되고, 그 학생의 생년월일·수강·동아리는 위에서 그 학생만 올립니다.
      </p>

      <h3 className={styles.sectionTitle} style={{ marginTop: 24 }}>
        🔑 담임 비밀번호 권한
      </h3>
      <AdminPasswordAu data={data} graph={graph} />
    </div>
  );
}
