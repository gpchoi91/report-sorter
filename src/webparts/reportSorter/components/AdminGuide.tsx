import * as React from 'react';
import { Link } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, IDriveItem } from '../services/graph';
import { BACKUP_FOLDER } from '../services/processor';

/** 관리 담당자용 안내. 접혀 있고, 열 때만 명단 파일 링크를 찾는다 */
export function AdminGuide({ data, graph, config }: { data: IAppData; graph: Graph; config: IAppConfig }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [roster, setRoster] = React.useState<IDriveItem | undefined>();

  React.useEffect(() => {
    if (!open || roster) return;
    graph
      .getItemByPath(data.rosterDriveId, config.rosterFilePath)
      .then(setRoster)
      .catch(() => undefined);
  }, [open, roster, graph, data.rosterDriveId, config.rosterFilePath]);

  const noEmail = data.homerooms.filter((h) => !h.teacherEmail);
  const fileName = config.rosterFilePath.split('/').pop();
  const folder = config.rosterFilePath.split('/').slice(0, -1).join(' › ');

  return (
    <details className={styles.admin} onToggle={(e) => setOpen((e.target as HTMLDetailsElement).open)}>
      <summary>🔧 관리 담당자 전용 안내 <span className={styles.muted}>(일반 선생님은 열지 않으셔도 됩니다)</span></summary>
      <div className={styles.adminBody}>
        <h4>1. 학생·담임 명단은 이 엑셀 하나에서 읽습니다</h4>
        <p>
          <b>{fileName}</b>{' '}
          {roster ? (
            <Link href={roster.webUrl} target="_blank">
              (파일 열기)
            </Link>
          ) : (
            <span className={styles.muted}>(링크를 찾는 중…)</span>
          )}
          <br />
          <span className={styles.muted}>위치: 사이트 문서 › {folder}</span>
        </p>
        <ul>
          <li>
            <b>&apos;{config.homeroomSheet}&apos; 시트</b>: 열 이름 <code>학년 · 반 · 담임 · 담임 이메일</code>. 담임이 바뀌면 이 시트를 고칩니다. 앱은
            &apos;담임 이메일&apos;로 담임을 찾고, 비어 있으면 이름으로 찾습니다.
          </li>
          <li>
            <b>&apos;{config.studentSheet}&apos; 시트(숨김)</b>: 열 이름 <code>학년 · 반 · 번호 · 이름 · 계정</code>. 전체 학생 명단입니다. 엑셀에서
            시트 탭을 오른쪽 클릭 › &apos;숨기기 취소&apos;로 열어 고친 뒤 다시 숨기면 됩니다.
          </li>
          <li>
            <b>수업·분반 조회</b>는 &apos;{config.courseSheet}&apos; 시트(열 <code>학년 · 블록 · 이동반 · 과목명 · 교사 · 개설강의실 · 개설과목</code>)와
            숨김 시트 &apos;{config.enrollSheetPrefix}…)&apos;(나이스 학생편성현황: <code>반 · 번호 · 성명 · 개설과목(학점) · 개설강의실</code>)를 읽어
            앱에서 계산합니다. 분반 명단·학생별 시간표 같은 수식 시트는 읽지 않으므로 마음대로 고쳐도 됩니다. 학기가 바뀌면 두 시트만 새로 채우면 됩니다.
            {data.timetable &&
              ` (지금: 수업 ${data.timetable.courses.length}개, 학생 ${data.timetable.students.length}명${
                data.timetable.unmatchedRows ? `, 편성표에 없는 수업 줄 ${data.timetable.unmatchedRows}개` : ''
              }${data.timetable.emptyRows ? `, 수강 정보 없는 줄 ${data.timetable.emptyRows}개` : ''})`}
            {data.timetableError && <span className={styles.badText}> 읽기 오류: {data.timetableError}</span>}
          </li>
          <li>
            <b>시간표 확인</b>은 명단 엑셀과 같은 폴더의 <code>시간표(담임, 반별).xlsx</code>에서 첫 칸이 &apos;교사&apos;·&apos;학급&apos;인 격자
            (요일 줄 + 교시 줄) 시트를 읽습니다. 학기가 바뀌면 같은 모양으로 내용만 바꾸면 됩니다.
          </li>
          <li>
            <b>선생님께 채팅 보내기</b>는 {config.teacherGroupMail || '학교 계정 전체'} 그룹 구성원만 보여 주며(config.ts의 teacherGroupMail), Entra 계정의 부서(department)로 묶고, 직함(jobTitle)에 &apos;부장&apos;이 들어간 선생님을 부장 묶음에 넣습니다.
          </li>
          <li>열 이름(첫 줄)은 바꾸지 마세요. 줄 순서나 다른 열은 자유롭게 바꿔도 됩니다. 고치면 앱을 새로 고침할 때 바로 반영됩니다.</li>
        </ul>
        <p className={styles.muted}>
          지금 읽은 명단: 담임 {data.homerooms.length}명, 학생 {data.students.length}명
          {noEmail.length > 0 && ` · 담임 이메일이 빈 반 ${noEmail.map((h) => `${h.grade}-${h.cls}`).join(', ')}`}
        </p>

        <h4>2. 보고서가 저장되는 곳</h4>
        <ul>
          <li>
            사이트 문서 › <b>{config.rootFolder}</b> › 2026학년도 › 104(담임 이름) › 활동명. 학년도는 3월에 자동으로 바뀝니다.
          </li>
          <li>반 폴더마다 <b>104 참여기록.xlsx</b>가 있고, 표(ParticipationLog)에 한 줄씩 쌓입니다. 열을 지우거나 이름을 바꾸지 마세요.</li>
          <li>
            담당 교사가 올린 원본은 학년도 폴더의 <b>{BACKUP_FOLDER}</b> › 활동명 › 일시 이름 폴더에 그대로 보관됩니다.
          </li>
        </ul>

        <h4>3. 새 학년도에 할 일</h4>
        <ol>
          <li>&apos;{config.homeroomSheet}&apos; 시트의 담임·이메일을 새 학년도로 고칩니다.</li>
          <li>숨김 시트 &apos;{config.studentSheet}&apos;에 새 학생 명단을 넣습니다.</li>
          <li>학기마다 &apos;{config.courseSheet}&apos;와 &apos;{config.enrollSheetPrefix}…)&apos; 시트를 새 학기 자료로 바꿉니다.</li>
          <li>학년도 폴더와 반 폴더는 첫 보고서를 올릴 때 자동으로 생깁니다.</li>
        </ol>

        <h4>4. 설정과 소스</h4>
        <ul>
          <li>
            사이트 주소, 최상위 폴더, 명단 파일 경로는 소스의 <code>src/webparts/reportSorter/services/config.ts</code>(DEFAULT_CONFIG)에 있습니다. 위쪽 &apos;📮 오류·개선 요청&apos;을 받을 사람도 같은 곳(feedbackEmail, feedbackName)에서 바꿉니다.
            SharePoint 앱(sppkg) 버전은 테넌트 속성 <code>ReportSorterConfig</code>로 덮어쓸 수 있습니다.
          </li>
          <li>
            웹 버전의 로그인 앱(Entra) ID는 <code>web/public/app-config.json</code>에 있습니다. 소스: GitHub 저장소 <code>gpchoi91/report-sorter</code>.
          </li>
          <li>
            ✨ Copilot 버튼은 Microsoft 365 Copilot 라이선스가 있는 교사만 쓸 수 있고, Entra 앱에 Copilot 권한 7가지(Sites.Read.All, Mail.Read,
            People.Read.All, OnlineMeetingTranscript.Read.All, Chat.Read, ChannelMessage.Read.All, ExternalItem.Read.All)와 관리자 동의가 필요합니다.
          </li>
        </ul>
      </div>
    </details>
  );
}
