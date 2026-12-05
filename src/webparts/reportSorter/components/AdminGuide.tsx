import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType } from '@fluentui/react';
import { REMIND_COLUMNS, REMIND_LIST } from '../services/classChange';
import { isStatus } from '../services/graph';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, IAppSettings, IPerson, adminList, isAdmin, saveSettings, scheduleFilePath } from '../services/config';
import { shortName } from '../services/classify';
import { PersonPicker } from './PersonPicker';
import { Graph, IDriveItem } from '../services/graph';
import { BACKUP_FOLDER } from '../services/processor';

/** 관리 담당자용 안내. 접혀 있고, 열 때만 명단 파일 링크를 찾는다 */
export function AdminGuide({
  data,
  graph,
  config,
  onSettings
}: {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  onSettings: (s: IAppSettings) => void;
}): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const [roster, setRoster] = React.useState<IDriveItem | undefined>();
  const [schedFile, setSchedFile] = React.useState<IDriveItem | undefined>();

  React.useEffect(() => {
    if (!open || roster) return;
    graph
      .getItemByPath(data.rosterDriveId, config.rosterFilePath)
      .then(setRoster)
      .catch(() => undefined);
    graph
      .getItemByPath(data.rosterDriveId, scheduleFilePath(config))
      .then(setSchedFile)
      .catch(() => undefined);
  }, [open, roster, graph, data.rosterDriveId, config.rosterFilePath]);

  const admins = adminList(config, data.settings);
  const amAdmin = isAdmin(config, data);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const [adminEdit, setAdminEdit] = React.useState<IPerson[] | undefined>();
  const [listState, setListState] = React.useState<{ busy?: boolean; url?: string; made?: boolean; error?: string }>({});
  const listName = config.remindListName || REMIND_LIST;
  const makeList = async (): Promise<void> => {
    setListState({ busy: true });
    try {
      const siteId = await graph.getSiteId(config.siteUrl);
      const found = await graph.getList(siteId, listName);
      const l = found || (await graph.createList(siteId, listName, REMIND_COLUMNS));
      setListState({ url: l.webUrl, made: !found });
    } catch (e) {
      setListState({
        error: isStatus(e, 403) ? '목록을 만들 권한이 없습니다. 사이트 소유자 계정으로 시도하거나 아래처럼 직접 만들어 주세요.' : (e as Error).message
      });
    }
  };

  const noEmail = data.homerooms.filter((h) => !h.teacherEmail);
  const fileName = config.rosterFilePath.split('/').pop();
  const folder = config.rosterFilePath.split('/').slice(0, -1).join(' › ');

  return (
    <details className={styles.admin} onToggle={(e) => setOpen((e.target as HTMLDetailsElement).open)}>
      <summary>🔧 관리 담당자 전용 안내 <span className={styles.muted}>(관리 담당자에게만 보입니다)</span></summary>
      <div className={styles.adminBody}>
        <h4>📁 앱 설정 폴더</h4>
        <p>
          관리 담당자·수업 변경 담당자·수업 변경 문구는 <b>편의 기능 설정.json</b>에, 선생님마다의 채팅 묶음·올린 기록·설명 보기 여부는{' '}
          <b>사용자 설정/계정.json</b>에 저장됩니다(이 컴퓨터가 아니라 학교 SharePoint라 어느 기기에서 열어도 같습니다).{' '}
          {data.settingsLoc.webUrl ? (
            <Link href={data.settingsLoc.webUrl} target="_blank">
              (앱 설정 폴더 열기)
            </Link>
          ) : (
            <span className={styles.badText}>공유 링크 폴더를 열지 못해 예전 위치({data.settingsLoc.path})를 쓰고 있습니다.</span>
          )}
        </p>

        <h4>👤 관리 담당자</h4>
        <p>
          지금 관리 담당자: <b>{admins.map((p) => `${p.name} 선생님`).join(', ')}</b>. &apos;📮 오류·개선 요청&apos;을 받고, 수업 변경 담당자와 관리
          담당자를 바꿀 수 있습니다.{' '}
          {amAdmin && <DefaultButton text="관리 담당자 바꾸기" onClick={() => setAdminEdit(admins.slice())} />}
        </p>
        {adminEdit && (
          <PersonPicker
            graph={graph}
            data={data}
            config={config}
            title="관리 담당자 바꾸기"
            subText="오류·개선 요청을 받고 담당자를 바꿀 수 있는 선생님입니다. 여러 명이면 요청이 모두에게 갑니다."
            initial={adminEdit}
            minCount={1}
            warn={(list) =>
              list.some((p) => (p.email || '').toLowerCase() === myMail)
                ? undefined
                : '선생님 자신이 빠져 있어 저장하면 더는 관리 담당자 기능을 쓸 수 없습니다.'
            }
            onSave={async (list) => {
              const next: IAppSettings = {
                ...data.settings,
                admins: list,
                updatedBy: shortName(data.me.displayName),
                updatedAt: new Date().toISOString()
              };
              await saveSettings(graph, data, next);
              onSettings(next);
              setAdminEdit(undefined);
            }}
            onDismiss={() => setAdminEdit(undefined)}
          />
        )}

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
            <b>시간표 확인</b>은 명단 엑셀과 같은 폴더의 <code>시간표(담임, 반별).xlsx</code>{' '}
            {schedFile ? (
              <Link href={schedFile.webUrl} target="_blank">
                (파일 열기)
              </Link>
            ) : (
              <span className={styles.muted}>(링크를 찾는 중…)</span>
            )}
            에서 첫 칸이 &apos;교사&apos;·&apos;학급&apos;인 격자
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

        <h4>4. 수업 변경 당일 알림 흐름(Workflows) 만들기 — 한 번만</h4>
        <p>
          수업 변경 안내에서 &apos;당일 알림&apos;을 켜고 보내면 앱이 사이트의 <b>&apos;{config.remindListName || '수업변경 알림'}&apos; 목록</b>(없으면 자동으로 만듦)에
          날짜·받는 사람·메시지를 적어 둡니다. 아래 흐름이 평일 아침마다 그날 줄을 읽어 1:1 채팅을 보냅니다. 수업 변경 안내 타일은
          담당 선생님과 관리 담당자에게만 보입니다. 담당자는 수업 변경 안내 화면 위쪽의 <b>[담당자 바꾸기]</b>로 관리 담당자만 바꿀 수 있고, 앱 설정 폴더의 편의 기능 설정.json에 저장됩니다.
        </p>
        <div style={{ display: 'flex', gap: 8, alignItems: 'center', flexWrap: 'wrap', margin: '6px 0' }}>
          <DefaultButton text={listState.busy ? '만드는 중...' : `📋 '${listName}' 목록 만들기(확인)`} disabled={listState.busy} onClick={makeList} />
          {listState.url && (
            <Link href={listState.url} target="_blank">
              목록 열기
            </Link>
          )}
        </div>
        {listState.url && (
          <MessageBar messageBarType={MessageBarType.success}>
            {listState.made ? '목록을 만들었습니다.' : '목록이 이미 있습니다.'} 이제 흐름의 List Name에서 &apos;{listName}&apos;을(를) 고를 수 있습니다.
          </MessageBar>
        )}
        {listState.error && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline>
            {listState.error}
          </MessageBar>
        )}
        <ol>
          <li>
            먼저 위 버튼으로 목록을 만듭니다(처음 한 번). 그다음 Teams 왼쪽 <b>…(앱 더 보기) › Workflows</b> 또는 <code>make.powerautomate.com</code> › <b>만들기 › 예약된 클라우드 흐름</b>. 이름
            &apos;수업 변경 당일 알림&apos;, 반복 <b>1주</b>, 요일 <b>월~금</b>, 시간 <b>7시 30분</b>, 표준 시간대 <b>(UTC+09:00) 서울</b>.
          </li>
          <li>
            <b>SharePoint › 항목 가져오기</b>: 사이트 주소 {config.siteUrl}, 목록 이름 &apos;{config.remindListName || '수업변경 알림'}&apos;, 필터 쿼리
            <br />
            <code>{"NotifyDate eq '@{formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'yyyy-MM-dd')}' and Sent eq 0"}</code>
          </li>
          <li>
            <b>각각에 적용</b>(value) 안에 <b>Microsoft Teams › 채팅 또는 채널에서 메시지 게시</b>: 게시자 <b>흐름 봇(Flow bot)</b>, 게시 위치{' '}
            <b>흐름 봇과 채팅</b>, 받는 사람 = 동적 콘텐츠 <b>받는 사람 이메일</b>, 메시지 = <b>메시지</b>.
          </li>
          <li>
            같은 &apos;각각에 적용&apos; 안에 <b>SharePoint › 항목 업데이트</b>: 같은 사이트·목록, ID = <b>ID</b>, 보냄 = <b>예</b>. (두 번 보내지
            않게 하는 표시)
          </li>
          <li>저장 후 &apos;테스트&apos;로 한 번 돌려 보세요. 알림은 &apos;Workflows&apos; 이름으로 도착합니다.</li>
        </ol>
        <p className={styles.muted}>
          목록을 직접 만들 때는 열을 <code>NotifyDate</code>(한 줄 텍스트), <code>ToEmail</code>(한 줄 텍스트), <code>Message</code>(여러 줄
          텍스트, 일반 텍스트), <code>Sent</code>(예/아니요, 기본 아니요), <code>Sender</code>(한 줄 텍스트) 이름으로 먼저 만든 뒤 표시 이름을 바꾸세요.
          흐름을 만든 계정이 이 목록을 읽고 고칠 수 있어야 합니다.
        </p>

        <h4>5. 설정과 소스</h4>
        <ul>
          <li>
            사이트 주소, 최상위 폴더, 명단 파일 경로는 소스의 <code>src/webparts/reportSorter/services/config.ts</code>(DEFAULT_CONFIG)에 있습니다. 관리 담당자는 위 [관리 담당자 바꾸기]로 바꾸며 앱 설정 폴더의 &apos;편의 기능 설정.json&apos;에 저장됩니다. 이 파일을 지우면 config.ts의 feedbackEmail({config.feedbackEmail})이 다시 관리 담당자가 됩니다(잠김 대비).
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
