import * as React from 'react';
import { DefaultButton, Link, MessageBar, MessageBarType } from '@fluentui/react';
import { REMIND_COLUMNS, REMIND_LIST } from '../services/classChange';
import { isStatus } from '../services/graph';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData, configuredFileUrl } from '../services/config';
import { Graph } from '../services/graph';
import { BACKUP_FOLDER } from '../services/processor';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

/** 관리 › 파일·연결 탭 아래 도움말: 명단 엑셀 모양, 저장 위치, 새 학년도 할 일, 설정과 소스 */
export function AdminFilesHelp({ data, graph, config }: IProps): React.ReactElement {
  const [roster, setRoster] = React.useState<string | undefined>();
  const [schedFile, setSchedFile] = React.useState<string | undefined>();
  React.useEffect(() => {
    configuredFileUrl(graph, config, data, 'roster').then(setRoster).catch(() => undefined);
    configuredFileUrl(graph, config, data, 'schedule').then(setSchedFile).catch(() => undefined);
  }, [graph, config, data.rosterDriveId, data.settings.files]);
  const noEmail = data.homerooms.filter((h) => !h.teacherEmail);
  const fileName = '학생·담임 명단 엑셀';
  const folder = data.settings.files && data.settings.files.roster ? '관리에서 정한 공유 링크' : config.rosterFilePath.split('/').slice(0, -1).join(' › ');
  return (
    <details className={styles.admin}>
      <summary>📖 명단·시간표 엑셀 모양과 새 학년도 할 일</summary>
      <div className={styles.adminBody}>
        <h4>1. 학생·담임 명단은 이 엑셀 하나에서 읽습니다</h4>
        <p>
          <b>{fileName}</b>{' '}
          {roster ? (
            <Link href={roster} target="_blank">
              (파일 열기)
            </Link>
          ) : (
            <span className={styles.muted}>(링크를 찾는 중…)</span>
          )}
          <br />
          <span className={styles.muted}>위치: {folder}</span>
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
            <b>시간표 확인</b>은 시간표 엑셀{' '}
            {schedFile ? (
              <Link href={schedFile} target="_blank">
                (파일 열기)
              </Link>
            ) : (
              <span className={styles.muted}>(링크를 찾는 중…)</span>
            )}
            에서 첫 칸이 &apos;교사&apos;·&apos;학급&apos;인 격자
            (요일 줄 + 교시 줄) 시트를 읽습니다. 학기가 바뀌면 같은 모양으로 내용만 바꾸면 됩니다.
          </li>
          <li>
            <b>선생님께 채팅 보내기</b>는 &apos;선생님 명단&apos; 탭에서 정한 그룹 구성원을 보여 주며, Entra 계정의 부서(department)로 묶고, 직함(jobTitle)에 &apos;부장&apos;이 들어간 선생님을 부장 묶음에 넣습니다.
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

        <h4>5. 설정과 소스</h4>
        <ul>
          <li>
            사이트 주소와 보고서 최상위 폴더는 소스의 <code>src/webparts/reportSorter/services/config.ts</code>(DEFAULT_CONFIG)에 있습니다. 파일 위치·관리자·담당자·기능 켜기/끄기는 이 관리 화면에서 바꾸며 앱 설정 폴더의 &apos;편의 기능 설정.json&apos;에 저장됩니다. 이 파일을 지우면 config.ts의 feedbackEmail({config.feedbackEmail})이 다시 관리자가 됩니다(잠김 대비).
            SharePoint 앱(sppkg) 버전은 테넌트 속성 <code>ReportSorterConfig</code>로 덮어쓸 수 있습니다.
          </li>
          <li>
            웹 버전의 로그인 앱(Entra) ID는 <code>web/public/app-config.json</code>에 있습니다. 소스: GitHub 저장소 <code>gpchoi91/report-sorter</code>.
          </li>
          <li>
            ✨ Copilot 버튼은 Microsoft 365 Copilot 라이선스가 있는 교사만 쓸 수 있고, Entra 앱에 Copilot 권한 7가지(Sites.Read.All, Mail.Read,
            People.Read.All, OnlineMeetingTranscript.Read.All, Chat.Read, ChannelMessage.Read.All, ExternalItem.Read.All)와 관리자 동의가 필요합니다.
          </li>
          <li>
            채팅 보내기의 1:1 대화는 위임 권한 Chat.Read, 📅 모임 예약(모임 만들기·Outlook 바쁜 시간 보기)은 위임 권한 Calendars.ReadWrite, 1:1 대화의 내 메시지 삭제는 위임 권한 Chat.ReadWrite가 필요합니다. Entra 관리 센터 › 앱 등록 ›
            이 앱 › API 권한 › 권한 추가 › Microsoft Graph › 위임된 권한에서 추가하고 &apos;관리자 동의 허용&apos;을 한 번 누르면 선생님들은 따로 할 일이 없습니다.
          </li>
        </ul>
      </div>
    </details>
  );
}

/** 관리 › 알림·자동화 탭: 수업 변경 당일 알림 목록과 Workflows 흐름 안내 */
export function AdminAutomation({ graph, config }: IProps): React.ReactElement {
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
  return (
    <div>
        <h4>수업 변경 당일 알림 흐름(Workflows) 만들기 — 한 번만</h4>
        <p>
          수업 변경 안내에서 &apos;당일 알림&apos;을 켜고 보내면 앱이 사이트의 <b>&apos;{config.remindListName || '수업변경 알림'}&apos; 목록</b>(없으면 자동으로 만듦)에
          날짜·받는 사람·메시지를 적어 둡니다. 아래 흐름이 평일 아침마다 그날 줄을 읽어 1:1 채팅을 보냅니다. 수업 변경 안내 타일은
          담당 선생님과 관리자에게만 보입니다.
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
        <h4>시험 감독 알림의 채널 예약 게시를 쓰려면 — 위 흐름에 한 번만 더하기</h4>
        <p className={styles.muted}>
          시험 감독 알림은 채널에 올릴 줄의 받는 사람을 <code>channel|팀 id|채널 id</code>로 적어 둡니다. 위 흐름의 &apos;각각에 적용&apos; 안을 이렇게 바꿉니다.
        </p>
        <ol>
          <li>
            &apos;메시지 게시&apos; 앞에 <b>조건</b>을 넣습니다: <code>{"startsWith(items('각각에_적용')?['ToEmail'], 'channel|')"}</code> 이 <b>true</b>와 같음.
          </li>
          <li>
            <b>예</b> 쪽: <b>Microsoft Teams › 채팅 또는 채널에서 메시지 게시</b>, 게시자 <b>흐름 봇</b>, 게시 위치 <b>Channel</b>, 팀 = 사용자 지정 값{' '}
            <code>{"split(items('각각에_적용')?['ToEmail'], '|')[1]"}</code>, 채널 = 사용자 지정 값 <code>{"split(items('각각에_적용')?['ToEmail'], '|')[2]"}</code>, 메시지 ={' '}
            <b>메시지</b>.
          </li>
          <li>
            <b>아니요</b> 쪽: 원래 있던 &apos;흐름 봇과 채팅&apos; 메시지 게시를 옮겨 둡니다. &apos;항목 업데이트(보냄 = 예)&apos;는 조건 밖(아래)에 그대로 둡니다.
          </li>
        </ol>
        <h4>시험 감독 알림의 예약 채널 게시를 알림 배너(배경 이미지)로 보내려면 — 위 채널 조건의 &apos;예&apos; 쪽 바꾸기</h4>
        <p className={styles.muted}>
          앱이 배너 게시 내용(JSON)을 목록의 <code>Body</code>(게시 본문) 칸에 적어 둡니다. 흐름이 Teams 커넥터의 &apos;Graph HTTP 요청&apos;으로 그대로 올리고, 실패하면 지금처럼 글(메시지)로 올립니다. 배너는 흐름을 만든 분
          이름으로 올라갑니다.
        </p>
        <ol>
          <li>
            채널 조건의 <b>예</b> 쪽 맨 위에 <b>조건</b>을 하나 더 넣습니다: <code>{"empty(items('각각에_적용')?['Body'])"}</code> 이 <b>false</b>와 같음.
          </li>
          <li>
            그 <b>예</b> 쪽에 <b>Microsoft Teams › Microsoft Graph HTTP 요청 보내기</b>(Send a Microsoft Graph HTTP request): URI ={' '}
            <code>{"https://graph.microsoft.com/v1.0/teams/@{split(items('각각에_적용')?['ToEmail'],'|')[1]}/channels/@{split(items('각각에_적용')?['ToEmail'],'|')[2]}/messages"}</code>
            , 메서드 <b>POST</b>, 본문 = 식 <code>{"json(items('각각에_적용')?['Body'])"}</code>, 콘텐츠 형식 <code>application/json</code>.
          </li>
          <li>
            바로 아래에 원래의 <b>채널 메시지 게시(흐름 봇, 메시지)</b>를 하나 더 넣고, ⋯ › <b>실행 후 구성</b>에서 &apos;Graph HTTP 요청&apos;이 <b>실패함·시간 초과</b>일 때만 돌게 합니다(배너가 거절되면 글로 대신
            올림).
          </li>
          <li>
            이 조건의 <b>아니요</b> 쪽에는 원래의 채널 메시지 게시를 둡니다. 조건 밖의 <b>항목 업데이트(보냄 = 예)</b>는 아래 &apos;못 보낸 알림을 앱에 표시하려면&apos;처럼 성공·실패를 나눕니다.
          </li>
        </ol>
        <h4>실패하면 3번까지 다시 보내고 앱에 &apos;⚠ 안 감&apos;으로 표시하려면 — 항목 업데이트를 둘로 나누기</h4>
        <p className={styles.muted}>
          실패하면 <code>Tries</code>(실패 횟수)를 1 늘리고 보냄은 그대로 두어 10분 뒤 다시 보냅니다. 3번째 실패에서 보냄 = 예로 바꾸어 멈춥니다. 앱 예약 목록에는 &apos;⚠ 다시 시도 중(n/3)&apos;, 멈추면
          &apos;⚠ 안 감&apos;으로 보입니다(<code>SendError</code>·<code>Tries</code> 열은 관리 › 알림·자동화를 열면 앱이 만들어 둡니다).
        </p>
        <ol>
          <li>
            지금의 <b>항목 업데이트</b>(보냄 = 예): ⋯ › <b>실행 후 구성</b>에서 바로 위 조건(채널 조건)이 <b>성공</b>일 때만 체크합니다.
          </li>
          <li>
            그 옆에 <b>병렬 분기 추가</b> › <b>SharePoint › 항목 업데이트</b>를 하나 더: 같은 사이트·목록, ID = <b>ID</b>, 실패 횟수(Tries) = 식{' '}
            <code>{"add(coalesce(items('각각에_적용')?['Tries'],0),1)"}</code>, 보냄 = 식 <code>{"greaterOrEquals(add(coalesce(items('각각에_적용')?['Tries'],0),1),3)"}</code>, 못 보냄(SendError) ={' '}
            <code>{"실패 @{formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'HH:mm')}"}</code>. ⋯ › 실행 후 구성에서 채널 조건이 <b>실패함·시간 초과됨</b>일 때만 체크합니다.
          </li>
          <li>배너가 실패해도 글로 대신 올라갔으면 &apos;보냄&apos;입니다. 배너와 글이 모두 실패했거나 1:1 채팅이 실패했을 때만 실패로 셉니다. 저녁 18:50 뒤에는 흐름이 돌지 않으니 그 전에 3번을 다 못 채우면 &apos;다시 시도 중&apos;으로 남습니다.</li>
        </ol>
        <h4>시험 감독 알림의 예약 시간 바꾸기를 쓰려면 — 위 흐름을 이렇게 바꾸기</h4>
        <p className={styles.muted}>
          시험 감독 알림에서 아침 7:30이 아닌 시간을 고르면 목록의 <code>NotifyTime</code>(알림 시간, 예: 09:00)에 적어 둡니다. 비어 있는 줄(다른 기능)은 그대로 7:30에 갑니다.
        </p>
        <ol>
          <li>
            흐름의 <b>반복</b>(Recurrence): 간격 <b>1주</b>, 요일 <b>월~금</b>, 시간(At these hours) <b>6~18</b>을 모두, 분(At these minutes) <b>0, 10, 20, 30, 40, 50</b>.
          </li>
          <li>
            &apos;각각에 적용&apos; 맨 위에 <b>조건</b>을 넣고 식{' '}
            <code>{"lessOrEquals(if(empty(items('각각에_적용')?['NotifyTime']),'07:30',items('각각에_적용')?['NotifyTime']), formatDateTime(convertFromUtc(utcNow(),'Korea Standard Time'),'HH:mm'))"}</code>{' '}
            이 <b>true</b>와 같음. 원래 있던 단계(채널 조건·메시지 게시·항목 업데이트)를 모두 <b>예</b> 쪽으로 옮기고, 아니요 쪽은 비워 둡니다.
          </li>
          <li>이렇게 하면 7:30 줄은 7:30에, 9:00 줄은 9:00에 한 번만 갑니다(보낸 줄은 &apos;보냄&apos;이 되어 다시 안 감).</li>
        </ol>
        <p className={styles.muted}>
          목록을 직접 만들 때는 열을 <code>NotifyDate</code>(한 줄 텍스트), <code>NotifyTime</code>(한 줄 텍스트, 비워 둠), <code>ToEmail</code>(한 줄 텍스트), <code>Message</code>(여러 줄
          텍스트, 일반 텍스트), <code>Sent</code>(예/아니요, 기본 아니요), <code>Sender</code>(한 줄 텍스트) 이름으로 먼저 만든 뒤 표시 이름을 바꾸세요.
          흐름을 만든 계정이 이 목록을 읽고 고칠 수 있어야 합니다.
        </p>

    </div>
  );
}
