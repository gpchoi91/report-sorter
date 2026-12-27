/**
 * 관리자 인수인계 문서(Word .docx) 만들기(1.77.0).
 * 내용은 services/yearChecklist.ts의 YEAR_STEPS와 담당자 목록(services/roles.ts)에서 만든다 → 체크리스트 화면과 어긋나지 않는다.
 * 다음 관리자가 고쳐 쓰기 쉽게 Word로 만든다(라이브러리 없이 WordprocessingML을 직접 쓰고 jszip으로 묶음).
 */
import { loadJSZip } from './zip';
import {
  API_KEY_YEAR_NOTE,
  CHANGES_241_NOTE,
  CHANGES_NEXT_NOTE,
  COURSE_HOMONYM_NOTE,
  DEPLOY_ORDER,
  FLOW_TEST_NOTE,
  FORMAL_NAME_RULES,
  IStepRecord,
  IYearStep,
  LEGACY_PAGE_NOTE,
  NEXT_VERSION,
  NO_STUDENT_SCOPE_NOTE,
  OLD_API_RUN_NOTE,
  OLD_CONNECTOR_KEY_NOTE,
  REMIND_LOG_NOTE,
  STUDENT_UPN_NOTE,
  RUNNER_MARK_NOTE,
  RUNNER_REPREPARE_NOTE,
  TEAM_CONSENT_PERMS_TEXT,
  TEAM_CONSENT_RETRY_NOTE,
  YEAR_GROUPS,
  YEAR_STEPS,
  isDocOnly,
  stepBrief
} from './yearChecklist';
import { FORMAL_NAME_HOWTO } from './studentName';
import { ORIGIN_STALE_DAYS, ROLE_RECORD_FILE } from './adminRecord';
import { GUARD_FIELDS_TEXT } from './roleGuard';
import { GRAPH_RUNBOOK_VERSION } from './graphRunbook';
import { SAVED_DIR, SAVED_NAME, USER_VERSIONS_BUTTON } from './savedMsgs';
import { notYetLive } from './config';
import { CENTER_FOLDER } from './centerFolder';
import { HELPER_AGENT_HANDOVER_NOTE } from './helperAgent';
import { GRANT_FILE } from './classFileLock';
import { PW_AU_NAME, PW_GRANT_FILE } from './pwGrant';
import { PW_RUNBOOK_NAME } from './pwGrantRunbook';
import { PW_DAILY, PW_SCHED } from './pwGrantStore';

export interface IHandoverRole {
  /** 설정 키(표 줄 열쇠) */
  key: string;
  role: string;
  people: string[];
  changedBy?: string;
  changedAt?: string;
  /** 이번 준비 기간(지난해 11월 이후)에 바꿨나 */
  changedThisPrep: boolean;
  /** 관리자가 '이 담당자로 확인'을 누른 기록 */
  confirmedBy?: string;
  confirmedAt?: string;
}

export interface IHandoverInput {
  year: number;
  appName: string;
  appVersion: string;
  madeBy: string;
  madeAt: Date;
  recs: { [id: string]: IStepRecord };
  roles: IHandoverRole[];
  scopes: { scope: string; why: string }[];
  /** 앱 운영 정보(이름·값) */
  facts: { label: string; value: string }[];
  /** 그 항목의 화면이 지금 있나(없으면 '만드는 중' 안내를 넣는다) */
  ready: (s: IYearStep) => boolean;
  steps?: IYearStep[];
  /** 기능을 쓸 때만 동의하는 권한(문서 4장) */
  extraScopes?: { scope: string; why: string }[];
  /** 테스트 주소에서 만든 문서(제목에 표시) */
  test?: boolean;
}

export interface IHandoverFactsInput {
  /** 운영 앱 주소(없으면 기본 안내) */
  appLink?: string;
  /** 앱 설정 폴더 웹 주소 */
  settingsUrl?: string;
  /** 보고서 저장 폴더 이름 */
  rootFolder: string;
  /** 기본 관리자(config.ts feedbackEmail) */
  feedbackEmail?: string;
  /** 학교 자료 폴더(DATA_FOLDER) */
  dataFolder: string;
  /** 앱 설정 최상위 폴더(APP_ROOT_FOLDER) */
  appRootFolder: string;
}

/**
 * 인수인계 문서 5장 '앱 운영 정보'. 화면(AdminYearChecklist)에서 쓰고, 글이 낡지 않았는지 시험에서 확인한다.
 * 파일 이름은 코드 상수를 그대로 쓴다(2.4.x 2회차 인수인계: 권한 명단·API·배포·저장한 메시지).
 */
export function handoverFacts(o: IHandoverFactsInput): { label: string; value: string }[] {
  return [
    { label: '앱(운영)', value: o.appLink || 'Teams 앱 ‘대진고 편의 기능’ · https://gpchoi91.github.io/report-sorter/' },
    { label: '테스트 주소', value: 'https://gpchoi91.github.io/report-sorter/staging/ (Teams 앱 ‘대진고 편의 기능(테스트)’, 관리자만. 쓰기는 ‘(테스트)’ 폴더와 나와의 채팅으로만 감)' },
    {
      label: '학교 전체 설정',
      value: `앱 설정 폴더의 ‘편의 기능 설정.json’(⚙️ 관리 화면에서 바꿈). 관리자·담당자 명단은 이 파일이 아니라 같은 폴더의 ‘${ROLE_RECORD_FILE}’에 있고, 설정 파일의 명단은 사본일 뿐 권한을 주지 않습니다. 체크 기록은 같은 폴더의 ‘새 학년도 체크리스트.json’`
    },
    {
      label: '권한 명단(지우지 말 것)',
      value: `‘00. 앱 설정’ 폴더의 ‘${ROLE_RECORD_FILE}’. 앱은 기본 관리자가 저장한 버전부터 시작해 이미 믿은 관리자가 저장한 버전만 믿습니다. 담당자는 이 파일을 고칠 수 없어, 자기 명단을 넘기면 ‘인수인계 요청’으로 남고 관리자가 담당자·권한 맨 위에서 ‘반영’합니다(요청한 분이 그 명단의 담당자인지 앱이 다시 확인하고, 설정 파일 버전 기록의 ‘고친 사람’과 요청한 분을 견줘 이름 옆에 ‘고친 사람 기록으로도 이분’ 또는 ‘⚠ …다른 분…’·‘⚠ 누가 남겼는지 확인하지 못함’을 붙임. 견주기 전이나 다른 분이면 ‘반영’ 단추가 꺼짐. 고친 사람 기록도 틀릴 수 있어 반영 전에 요청한 분께 한 번 확인함. 반영 직전에 앱이 요청과 고친 사람 기록을 다시 보고, 그사이 요청 내용이 바뀌었거나 다른 분이 마지막으로 바꿨거나 다시 확인하지 못했으면 반영하지 않고 까닭을 알림(앱을 다시 열거나 잠시 뒤 다시 누름). 관리자 명단 바꾸기 요청은 받지 않음). ${GUARD_FIELDS_TEXT}도 이 파일로 보호됩니다(‘지금 값으로 보호 시작’ 뒤로는 설정 파일을 직접 고쳐 넓힌 값을 무시. 새로 보호하는 칸이 생긴 버전(예: 지도 당번표 링크, 지도 당번 선생님)을 올린 뒤에는 관리자가 한 번 더 누름. ‘명단 옮기기 확인’으로 권한 명단 파일의 값을 받을 때 지금 설정보다 넓은 값과 확인되지 않은 링크는 받지 않고 ‘⚠ 권한 명단 파일에 적혀 있었지만 받지 않은 값’으로 보여 줌). 그래서 이 파일을 지우거나 이름·자리를 바꾸지 말고, 앱 설정 문서 라이브러리의 버전 관리(라이브러리 설정 › 버전 관리 설정 › 주 버전 만들기)를 끄지 않습니다. 파일을 잃거나 믿을 수 없게 되면 기본 관리자만 관리 › 담당자·권한에서 다시 저장할 수 있습니다. 새 버전으로 올린 뒤 처음에는 기본 관리자가 ‘명단 옮기기 확인’을 눌러야 다른 관리자·담당자 권한이 살아납니다. 기본 관리자는 적어도 ${ORIGIN_STALE_DAYS}일(약 4개월)마다, 늦어도 새 학년도 준비 때 한 번 담당자·권한에서 명단을 다시 저장합니다(오래되면 화면 맨 위에 ‘명단 다시 저장’이 보임)`
    },
    { label: '앱 설정 폴더', value: o.settingsUrl || '⚙️ 관리 › 파일·연결에서 확인' },
    { label: '보고서 저장 위치', value: `SharePoint 문서 › ${o.rootFolder} › {학년도} › {학년반(담임)} › {활동명} (학년도 폴더는 3월에 저절로 바뀜)` },
    { label: '봉사활동 저장 위치', value: 'SharePoint 문서 › 19. 봉사활동 › {학년도} › 00. 확인서 원본(활동별 확인서), {학년반(담임)}(반 봉사활동 기록 엑셀, 앱이 다시 만드는 파일이라 손으로 고치지 않음). 활동 내용과 나이스에 넣음 표시는 앱 설정 폴더 › 봉사활동 › {학년도}. 확인서 읽기 도구(PDF.js·Tesseract·rhwp)는 웹 앱 안에 함께 들어 있어 바깥 주소로 내용을 보내지 않음' },
    {
      label: '출결 기록 저장 위치',
      value: '앱 설정 폴더 › 우리 반 › {학년도}학년도 › 학생 정보 › ‘학생 상세 {학년}-{반}.xlsx’의 ‘출결’ 시트(그 반 담임과 관리자만). 반 파일이 없으면 기록이 남지 않음. 새 학년도 명단으로 바꾸면 지난 기록은 화면에 나오지 않고 파일은 관리자만 열 수 있음'
    },
    {
      label: '학생 비밀번호 변경 권한',
      value: `⚙️ 관리 › 학생 비밀번호 권한에서 선생님께 잠시 주는 권한. 목록은 앱 설정 폴더의 ‘${PW_GRANT_FILE}’이고, 마지막으로 고친 분이 관리자일 때만 믿으니 손으로 고치지 않음. Azure 실행기의 실행 프로그램 ‘${PW_RUNBOOK_NAME}’과 ‘${PW_SCHED}’로 시작하는 예약(날마다 도는 ‘${PW_DAILY}’ 포함), Entra 관리 단위 ‘${PW_AU_NAME}…’가 권한을 주고 끝 시각에 거두므로 지우지 않음`
    },
    {
      label: '시간표 짜기 초안',
      value: `짜는 분(관리자나 담당자) 본인 OneDrive의 ‘${SAVED_DIR}/시간표 짜기.json’에만 있음. 계정이 지워지면 함께 없어지니, 떠나기 전에 시간표 짜기 › 고치고 받기에서 엑셀로 받아 이어서 맡을 분께 넘김`
    },
    ...(notYetLive('classAssign')
      ? []
      : [
          {
            label: '반 배정 자료',
            value: `맡은 분(관리자나 담당자) 본인 OneDrive의 ‘${SAVED_DIR}/반 배정.json’에만 있음(학생 성적과 떼어 놓을 학생이 들어 있어 다른 곳에 옮기지 않음). 넘길 때는 새 반 명단 엑셀만 넘기고, 다 끝나면 저장한 반 배정 › 성적과 떼기 목록 지우기를 누름`
          }
        ]),
    {
      label: '학교 자료 폴더',
      value: `SharePoint 문서 › ${o.dataFolder}: 학생 통합 자료·선생님 통합 자료(운영). 테스트 주소는 같은 이름 뒤에 (테스트)가 붙은 폴더의 복사본. 지도별 당번표 세 파일은 ${o.appRootFolder} 바로 아래 지금 자리 그대로. 예전 명단·시간표 파일은 그 자리에 그대로 두고 앱과 연결하지 않음(읽지도 쓰지도 않음). 그래서 통합 자료가 깨지면 모든 선생님 앱이 멈춥니다`
    },
    { label: '학생 시트 열', value: '학번·학년·반·번호·이름·MS 계정(학년도 뒤 두 자리_지금 학번@daejin.sen.hs.kr 형식, 학년 전환 때 바뀝니다)·센스쿨 계정(학기 초에 받은 센스쿨 아이디, 없으면 빈칸, 비밀번호는 적지 않음)·동아리·비고' },
    {
      label: '폴더 권한',
      value: `01. 학교 자료·01. 학교 자료(테스트): 상속을 끊고 선생님 그룹(지금은 ‘01. 교직원 라이선스’) 읽기, 관리자와 M365 간편 관리센터 담당자 편집. 지도 당번표 파일은 지금 권한 그대로. 앱이 따로 잠그는 파일: 권한 명단, 관리자 기록 폴더(관리자·담당자만), 반별 학생 상세 정보(그 반 담임과 관리자만), 연수증 파일(관리자·그 연수 담당자와 낸 선생님만). 잠금은 SharePoint 사이트 소유자인 관리자·담당자가 Teams나 웹에서 그 화면을 열 때 맞춰지고, 권한 명단을 믿을 수 없는 동안에는 맞추지 않고 기다립니다. 앱이 넣은 사람은 ‘00. 앱 설정/${CENTER_FOLDER}/${GRANT_FILE}’에 적어 그 사람만 빼고 손으로 넣은 권한은 둡니다(이 파일은 지우지 않음. 관리자·간편 관리센터 담당자가 아닌 분이 적은 기록이면 그 파일들은 ‘보류’로 두고 아무도 빼지 않음. 이때 화면에 ‘앱이 전에 넣었을 수 있는 분(…)이 아직 열 수 있습니다’ 안내가 뜨고, 관리자가 그 화면을 한 번 더 열면 지금 열어야 할 분이 아닌 분은 빠짐. 일부러 넣은 분이면 그 뒤 ‘액세스 관리’에서 다시 넣음). 반별 학생 정보·연수증 파일에 남은 이 사이트에 붙은 팀의 구성원 그룹·사이트 구성원·방문자 그룹·‘모든 사람’은 앱이 늘 빼고(다른 팀(Microsoft 365 그룹)은 두고 알림), 그 밖의 공유 링크·그룹이 남으면 정상으로 보이지 않으니 SharePoint ‘액세스 관리’에서 지움. 반별 학생 정보 파일은 이 기록으로 처음 맞출 때(이 앱 버전에서 처음이거나 기록 파일이 없거나 지워졌을 때)만 기록에 줄이 없는 파일에 이미 열 수 있던 사람을 손으로 공유한 분으로 보아 빼지 않고, 결과를 정상으로 보이지 않으며 ‘반별로 남은 분’에 반마다 남은 분의 이름(모르면 메일)을 보임. 담임과 확인해 맞지 않는 분은 ‘액세스 관리’에서 뺌. 그 뒤에는 줄이 없는 반 파일의 사람을 앱이 넣은 분으로 보아 지금 담임·관리자가 아니면 빼고, 믿지 못하는 기록에 줄이 없으면 보류. 처음 맞출 때 건너뛴 반(담임 메일을 정하지 못한 반)과 건너뛴 학년도(담임 명단을 읽지 못함·2월의 아직 끝나지 않은 학년도·오류로 멈춤)의 파일은 나중에 맞출 때도 처음 맞춤으로 봄(기록에 처음 맞춤을 마친 학년도 classYears와 그 학년도에서 아직 맞추지 못한 파일 classPending을 적고, 모든 학년도의 반 파일을 건너뛴 것 없이 맞춘 뒤에야 ‘모두 맞춤’ 표시 classes를 남김. classPending의 파일이 그사이 지워지거나 다시 만들어졌으면 모든 학년도를 끝까지 맞출 때 저절로 빠짐). 앱 2.4.0이 이미 처음 맞춤을 한 학교는 그때 건너뛴 반 파일도 ‘모두 맞춤’으로 적혀 있을 수 있어(기록만으로는 되돌릴 수 없음), 그 파일에 손으로 공유한 분(부담임 등)이 다음 맞춤에서 빠졌으면 ‘액세스 관리’에서 다시 넣음. 기록 저장에 실패하면 화면에 알리고 정상으로 보이지 않음`
    },
    {
      label: '소스와 배포',
      value: `GitHub 저장소 gpchoi91/report-sorter. main에 올리면 테스트 주소에 반영, 운영은 GitHub › Actions › ‘운영 배포 / 되돌리기’로 올리고 되돌림(API도 기본으로 같은 커밋으로 함께 올라감. ‘API 서버(피클·Claude 연결)는 그대로 두기’는 켜지 않음. 개인정보 지침 전 API(2.4.5 이하 등)로 되돌릴 때는 API는 그대로 두고 웹만 되돌아감. 지침을 더 엄하게 한 main에서 옛 버전을 다시 올릴 때도 API는 그대로 두고 웹만(버전 숫자를 올린 지금 main을 올리면 API도 맞춰짐)). ${OLD_API_RUN_NOTE} ${DEPLOY_ORDER} ${RUNNER_REPREPARE_NOTE} 웹 배포는 바로 앞 배포의 화면 조각(assets)을 한 번 더 남겨 열어 둔 창이 깨지지 않게 함. API(피클·Claude 연결) 운영 배포는 main에서만, rs-api 환경 승인자가 승인해야 올라감. API 시험은 테스트 함수 앱(저장소 변수 AZURE_FUNCTIONAPP_NAME_TEST·AZURE_API_URL_TEST, 시험 키 비밀값 RS_SMOKE_KEY_TEST)에 test로 올려서 하고, 없으면 내 컴퓨터에서 RS_APP_ENV=test로 함. 배포 앱 daejin-rs-api-deploy(비밀번호 없는 페더레이션 로그인, 비밀값 AZURE_CLIENT_ID·AZURE_TENANT_ID·AZURE_SUBSCRIPTION_ID). 실행 프로그램 버전이 바뀐 배포 뒤 순서: 기본 관리자가 담당자·권한에서 ‘명단 옮기기 확인’(이미 옮겼으면 ‘지금 값으로 보호 시작’)을 먼저 누르고, 그다음 Azure 구독 소유자이면서 전역 관리자인 분이 실행기 자동 작업의 ‘자동 작업 다시 준비하기’를 누름(실행 프로그램 v${GRAPH_RUNBOOK_VERSION}은 권한 명단을 확인하기 전에는 폴더 권한 맞추기에서 사람을 더하기만 하고 빼지 않음)`
    },
    {
      // 12회차 R12F-2: 다음 버전에서 바뀐 것. 2.4.1로 되돌릴 때 주의 포함(R12F-11). 버전 숫자를 올리면 그 숫자로 바뀜(13회차 R13F-8)
      label: `${NEXT_VERSION}에서 바뀐 것`,
      value: CHANGES_NEXT_NOTE
    },
    {
      label: '2.4.1에서 바뀐 것',
      value: CHANGES_241_NOTE
    },
    {
      // 11회차 R11F-3: 운영에 올린 뒤 손으로 한 일이 됐는지 다음 관리자가 알 수 있게(다시 설치할 때 할 일도 같이)
      label: '운영 배포 기록(확인 줄)',
      value:
        '2.4.1 운영 반영: 2026-12-15(GitHub › Actions › ‘운영 배포 / 되돌리기’, 기록은 deploy/production-history). ' +
        '흐름 ‘예약 알림 보내기’ 매일·0~23시와 성공 쪽 ‘보냄 = 예’ 뒤 따로 보낸 시각(SentAt) 넣음: (넣은 날을 손으로 적기). ' +
        '실행기 ‘자동 작업 다시 준비하기’(v24, 2.4.1): (누른 날을 손으로 적기). ' +
        `${NEXT_VERSION}의 실행기 v${GRAPH_RUNBOOK_VERSION} ‘자동 작업 다시 준비하기’(학생 명단 맞추기 켠 채): (누른 날을 손으로 적기). ` +
        '보낸 시각 업데이트에 제목·보냄 = 예도 적고(항목 업데이트는 세 곳 모두 제목 = 제목) 예약 시각 20분 뒤 실행 기록 ‘성공’ 확인(운영 배포 순서 ⓪ ㉯): (확인한 날을 손으로 적기). ' +
        `${NEXT_VERSION} 운영 배포 날 학생을 넣을 수 없는 팀 첫 등록(운영 배포 순서 ③-2, 지금 있는 교직원 팀을 형식과 상관없이): (더한 날·팀 수를 손으로 적기). ` +
        `Entra 웹 버전 앱에 ${TEAM_CONSENT_PERMS_TEXT} 더하고 관리자 동의 허용(운영 배포 순서 ⓪-2, 팀에 구성원 넣기. 점검·정보 ‘🔑 앱 권한’ 표에서 ‘✅ 이 계정에 있음’, Entra ‘상태’ 칸에서 학교 전체 동의 확인): (동의한 날을 손으로 적기). ` +
        '흐름이나 실행기를 새로 만들거나 다른 계정으로 옮기면 운영 배포 순서 ⓪(흐름 확인)과 실행 프로그램 다시 준비를 다시 하고 그 두 줄의 날짜를 고쳐 적습니다.'
    },
    {
      label: '학생 정식 이름(외국 이름)',
      value: `${FORMAL_NAME_HOWTO} ${FORMAL_NAME_RULES}`
    },
    {
      label: '예전 SharePoint 웹 파트(2.4.0)',
      value: `${LEGACY_PAGE_NOTE} ${RUNNER_MARK_NOTE}`
    },
    {
      label: 'API 서버(피클·Claude 연결)',
      value: 'Azure 함수 앱 daejin-rs-api(리소스 그룹 rs-report-sorter, 키 기록은 Blob ‘rs-api’ 컨테이너). 함수 앱 설정 RS_TOKEN_KEY는 바꾸지 않음(바꾸면 모든 키가 못 쓰게 됨), TZ=Asia/Seoul, RS_APP_ENV=production. 떠나는 분의 키는 /setup ‘내 키 보기·지우기’나 관리자용 키 admin-key-revoke로 지움. 최근 쓴 선생님 몇 분(기본 16명, 함수 앱 설정 RS_DATA_CACHE_PEOPLE)의 앱 자료를 10분 동안 들고 쓰고, 기능 켜기·끄기·특별실 설정과 관리자·담당자 명단(권한 명단 파일)은 1분마다 다시 봄(바뀌면 모든 분 자료를 새로 읽음). Microsoft(Graph) 호출은 하나 45초, 요청 과다 대기 한 번 20초·합 60초까지, 요청 하나는 200초 안에 답함(넘으면 504. 쓰기가 다시 열리면 끊긴 쓰기는 끝난 지 2분 안에 같은 내용으로 다시 보낼 때 앞 결과를 한 번 돌려줌, 답 머리글 X-RS-Replayed: 1, Idempotency-Key를 붙이면 24시간). 2.4.4부터 읽기만 함: 채팅 보내기·특별실 예약과 취소·투표·올리기 같은 쓰기는 닫혀 있고(키 관리만 예외), 학생은 학년·반·번호·학번으로만 넘김(이름·계정 없음, 저장소 docs/api-privacy-policy.md 개인정보 지침. 지침 전 버전으로 되돌릴 때는 API는 그대로 두고 웹만 되돌아감). ' + API_KEY_YEAR_NOTE + ' ' + OLD_CONNECTOR_KEY_NOTE + ' 소유자(IAM): (인계할 때 손으로 적기)'
    },
    {
      label: '기본 관리자(잠김 대비)',
      value: `소스 config.ts의 feedbackEmail(${o.feedbackEmail || '없음'}). 권한 명단 파일이 없거나 믿을 수 없을 때도 이 계정은 관리자이고, 명단을 다시 저장할 수 있는 사람도 이 계정뿐입니다. 넘기는 순서: ① 지금 기본 관리자가 담당자·권한 맨 위 ‘다음 기본 관리자 정하기’(고른 분은 관리자 명단에 들어가고 지금 기본 관리자도 관리자로 남음) ② 새 분이 앱에서 ‘기본 관리자 인수 확인’을 누름(지정한 뒤에 눌러야 함. 지정 전에 새 분이 저장한 기록은 세지 않음) ③ ‘인수 확인을 마쳤습니다’가 보인 뒤 소스를 새 메일로 고쳐 다시 배포(웹·API)하고 실행기 자동 작업을 다시 저장 ④ 배포한 날 새 기본 관리자가 담당자·권한 화면을 열어 ‘기본 관리자 넘기기가 끝났습니다’와 명단이 그대로인지 보고, 그 옆 ‘명단 다시 저장’을 누름. ④를 누르면 앞 기본 관리자와 넘긴 날(기본 관리자였던 마지막 날)·다음 기본 관리자를 정한 분이 권한 명단에 남고, 지난 기본 관리자 기록은 다음 넘기기 뒤에도 끝난 날과 함께 남음(최근 20번까지). 그래서 넘기기 전 연수증 ‘확인’ 표시도 그때 명단대로 보아 판정이 그대로임(④ 전에는 ‘다시 확인 필요’로 보일 수 있으니 넘기기 전에 정리해 둠. 이 기록이 없는 앞 버전에서 다음 기본 관리자를 정했으면 ③ 전에 지금 기본 관리자가 이 버전 앱에서 명단을 한 번 다시 저장. 못 했어도 앱이 권한 명단 버전 기록으로 앞 기본 관리자를 찾아 봄: 믿은 버전 기록으로 알면 저절로 적고, 지난 버전 내용으로 짐작만 되면 지금 기본 관리자에게 앞 기본 관리자로 보이는 분을 보임: 넘기기를 마친 뒤에는 ‘넘기기를 마쳤습니다’ 노란 막대 하나에 ‘…지난 버전으로 짐작한 분이 있습니다: 이름(메일)’과 ‘앞 기본 관리자로 적기’·‘넘기기 기록 지우기’ 단추, 따로 뜰 때는 노란 막대 ‘앞 기본 관리자로 보이는 분: 이름(메일)’과 ‘앞 기본 관리자로 적기’ 단추. 맞을 때만 ‘앞 기본 관리자로 적기’를 누르고, ‘넘기기 기록 지우기’를 먼저 누르면 짐작한 분도 사라져 더는 적을 수 없음). 다음 기본 관리자를 정해 둔 동안에는 그분과 지금 기본 관리자를 관리자 명단에서 뺄 수 없음. ①~③ 사이에는 옛 기본 관리자가 명단을 고치지 않음(고쳤으면 ②를 다시). 지금 기본 관리자 계정을 이미 쓸 수 없으면 ③ 뒤 새 기본 관리자가 담당자·권한에서 명단을 확인하고 ‘명단 옮기기 확인’(또는 다시 만들기)을 누름. ④를 눌러 ‘넘기기를 마쳤습니다’가 보인 뒤, 앞 기본 관리자가 더 필요 없을 때 ‘넘기기 기록 지우기’를 누르고 관리자 명단에서 뺌(④ 전에는 ‘넘기기 기록 지우기’가 보이지 않음). 다음 기본 관리자를 이 기록이 없는 앞 버전에서 정했고 ③ 전에 다시 저장하지 못했으면 ‘넘기기를 마쳤습니다’와 함께 앞 기본 관리자를 알 수 없다는 안내가 보임: 그때는 넘기기 전 연수증 ‘확인’이 ‘다시 확인 필요’로 보이면 그 연수 담당자가 한 번 더 확인(‘명단 다시 저장’으로는 이 기록이 생기지 않지만, 명단이 오래되었다는 ‘명단 다시 저장’ 안내가 따로 보이면 그것은 그대로 함)`
    },
    {
      label: '예약 알림 흐름(Power Automate)',
      value: '‘예약 알림 보내기’ 흐름 권장 설정: ‘SharePoint 항목 가져오기’ 고급 옵션 상위 개수 5000과 설정 › 페이지 매김 켜기·임계값 5000(안 하면 100개까지만 읽음), ‘각각에 적용’ 동시성 제어 켜기·병렬 3, 맨 위 반복(트리거) 동시성은 1 그대로(중복 발송 방지). 예약 알림 목록의 NotifyDate 열에 색인. 흐름은 매일(반복 요일 월~일 모두) 0시~밤 11시 50분(반복 시간 0~23시)에 돌아서 오늘 알림은 밤 11시 40분까지 건 것만 가고, 주말 예약도 그날 갑니다. 흐름의 ‘항목 업데이트(보냄 = 예)’ 단계 뒤에 보낸 시각을 적는 항목 업데이트(ID = ID, 제목 = 제목, 보냄 = 예, 보낸 시각(SentAt) = 식, 실패 횟수·못 보냄은 비움, 실행 후 구성 = 앞 업데이트 성공)를 따로 두어야 앱의 ‘예약 확인·보낸 기록’에 실제 보낸 시각이 보입니다. 보냄 = 예 업데이트에는 SentAt을 넣지 않습니다(그 업데이트가 실패하면 같은 알림이 다시 감). 제목은 목록의 필수 칸이라 항목 업데이트는 세 곳(보냄 = 예·보낸 시각·실패) 모두 제목 = 제목. 흐름을 다시 만들거나 넘겨줄 때 같은 값으로 맞춥니다. ' + FLOW_TEST_NOTE + ' 지도 당번 알림은 두 기기가 같은 때 같은 알림을 걸어도 각 기기가 자기가 이번에 건 알림만 지워 한 통만 남고(0통·2통이 되지 않음), 오늘 알림 날에 예전부터 걸려 있던 알림은 건드리지 않습니다. ‘당일 아침’(오늘 당번입니다) 알림은 저녁 9시가 지나면 오늘 것을 새로 걸지 않습니다. ' + REMIND_LOG_NOTE
    },
    { label: '학교 도우미(Copilot 에이전트)', value: HELPER_AGENT_HANDOVER_NOTE },
    { label: 'NEIS 인증키', value: '발급받은 계정: (인계할 때 손으로 적기, 키 자체는 적지 않음). 떠나는 분 계정의 키이면 새 관리자가 새로 받아 ⚙️ 관리 › 파일·연결에서 바꿈' },
    {
      label: '저장한 메시지',
      value: `선생님마다 본인 OneDrive의 ‘${SAVED_DIR}/${SAVED_NAME}’. 예전 공유 파일(00. 앱 설정 › 사용자 설정)의 옛 버전은 앱이 지움(웹은 AllSites.FullControl 관리자 동의 필요). 관리자는 ⚙️ 관리 › 파일·연결의 ‘${USER_VERSIONS_BUTTON}’로 모든 선생님 파일을 한 번에 지울 수 있음(지운 버전은 사이트 휴지통 1·2단계에서도 비움). 그래도 못 지운 파일은 관리자가 버전 기록 › 모든 버전 삭제 뒤 사이트 휴지통(1·2단계)에서 그 버전들만 지움`
    },
    {
      label: '채널 권한(웹 버전)',
      value:
        '채널에 올리는 기능(주간 계획·학적변동·시험 감독·알림 채널 고르기)을 처음 쓸 때 위임 권한 ChannelMessage.Send·Team.ReadBasic.All·Channel.ReadBasic.All 확인 창이 뜸. 두 번 거절하거나 창을 닫으면 앱은 까닭을 단정하지 않고 멈추며, 앱을 닫았다 다시 열기 전까지 창을 다시 띄우지 않음(다시 연 뒤 같은 단추를 누르고 ‘동의’). ‘채널 기능에 필요한 권한을 학교 관리자가 승인해야 합니다’는 창에서 관리자 승인 필요 오류가 실제로 왔을 때만 나오고, 그때 관리자는 Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 클라이언트 ID가 b4d31b71-cc7d-41c4-9956-6c987f54624f인 앱(웹 버전이 로그인하는 앱) › API 사용 권한에서 세 권한에 ‘관리자 동의 허용’을 누름(미리 해 두면 창이 뜨지 않음). 채널이 아닌 추가 권한 창을 닫았으면 같은 단추를 다시 누르게 안내함'
    },
    {
      // 12회차 R12F-2·R12F-9: 팀에 구성원 넣기 권한과 학생을 넣을 수 없는 팀 목록 위치
      label: '팀에 구성원 넣기(분반 명단·우리 반)',
      value:
        '선생님이 소유자인 ‘수업’ 형식 팀에만 학생을 구성원으로 넣습니다. 위임 권한 TeamMember.ReadWrite.All에 관리자 동의가 있어야 동작합니다. 창이 Team.ReadBasic.All도 함께 받으므로 두 권한에 동의합니다(웹 버전이 로그인하는 앱 › API 사용 권한, 운영 배포 순서 ⓪-2. 확인은 ⚙️ 관리 › 점검·정보 ‘🔑 앱 권한’ 표에서 TeamMember.ReadWrite.All 줄이 ‘✅ 이 계정에 있음’. 이 표는 로그인한 계정 기준이라 학교 전체 동의인지는 Entra 그 앱 › API 사용 권한의 ‘상태’ 칸이 ‘…에 대해 부여됨’인지로 봄). ' +
        `${TEAM_CONSENT_RETRY_NOTE} ${COURSE_HOMONYM_NOTE} ` +
        '🚫 학생을 넣을 수 없는 팀: ⚙️ 관리 › 파일·연결 맨 아래. 목록은 앱 설정 파일(편의 기능 설정.json)의 noStudentTeams에 있고, 권한 명단 보호를 시작했으면(⚙️ 관리 › 담당자·권한 ‘지금 값으로 보호 시작’) 보호값에도 저장돼 누가 설정 파일에서 손으로 지워도 다시 막힙니다. 보호를 시작하지 않았으면 파일에서 지운 팀은 더는 막히지 않습니다(학교 전체 팀(대진고등학교)만 코드가 늘 막음). 학년 전체·부서·협의 팀처럼 학생을 넣으면 안 되는 교직원 팀은 형식과 상관없이 관리자가 더합니다(Teams ‘팀 링크 가져오기’ 주소를 통째로 붙여 넣어도 됨, 관리자가 구성원이 아닌 팀은 Teams 관리 센터 › 팀 › 팀 관리에서 그 팀을 연 주소를 통째로 붙여 넣음(주소 끝의 팀 id를 씀), 새 학년도 체크리스트 ‘학생을 넣을 수 없는 팀 확인’). 실행기(v27)는 다시 준비한 뒤 이 목록(설정 파일)과 보호값을 모두 읽어 막습니다(목록이나 보호값을 잠시 못 읽으면 그동안 학생은 팀에 넣지 않음, 팀이 아닌 메일 그룹에는 그대로 넣음). ' +
        `${NO_STUDENT_SCOPE_NOTE} ${STUDENT_UPN_NOTE}`
    },
    {
      // 12회차 g3: Teams 탭 안에서도 열리는 바깥 링크(개발 인수)
      label: '바깥 링크(개발)',
      value:
        '바깥 링크는 ExternalLink·ExternalButton·ExternalFluentLink, 코드에서 열 때는 useExternalOpener(open·begin)로 만든다. 링크에 새 창 target을 직접 달거나 window.open을 직접 부르면 시험(round12g3)이 막는다. ' +
        '채팅·회람·주간 계획 본문(HTML) 속 링크는 웹 앱 맨 위 ExternalLinkCatcher가 Teams 탭 안에서 연다(Teams 밖에서는 아무것도 하지 않음).'
    },
    {
      label: '오류·개선 요청',
      value:
        '앱의 📮 오류·개선 요청은 관리자에게 갑니다. 한 기능 화면에서 예상 못 한 오류가 나면 ‘이 화면에서 예상하지 못한 문제가 생겼습니다’ 카드에 한국어 안내와 ‘🔄 다시 열기’만 보이고, 오류 원문은 접힌 ‘관리자용 자세히’ 안에 있음(선생님이 알려 오면 그 안의 글도 함께 받음)'
    }
  ];
}

export const DOCX_TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** XML에 넣을 수 없는 제어 문자를 빼고 특수 문자를 바꾼다 */
/** 짝 없는 서로게이트(깨진 이모지 조각)를 뺀다 */
function dropLoneSurrogates(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c >= 0xd800 && c <= 0xdbff) {
      const d = i + 1 < s.length ? s.charCodeAt(i + 1) : 0;
      if (d >= 0xdc00 && d <= 0xdfff) {
        out += s[i] + s[i + 1];
        i++;
      }
      continue;
    }
    if (c >= 0xdc00 && c <= 0xdfff) continue;
    out += s[i];
  }
  return out;
}

export function xmlText(s: string): string {
  return dropLoneSurrogates(String(s === undefined || s === null ? '' : s))
    .replace(/\r\n?/g, '\n')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function stamp(iso: string | Date | undefined): string {
  if (!iso) return '';
  const d = typeof iso === 'string' ? new Date(iso) : iso;
  if (isNaN(d.getTime())) return '';
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  // 날짜 중간에서 줄이 바뀌지 않게 붙임 빈칸
  return `${d.getFullYear()}.${p(d.getMonth() + 1)}.${p(d.getDate())}\u00A0${p(d.getHours())}:${p(d.getMinutes())}`;
}

/**
 * 역할 상태(2차 검토: 바꾼 기록만으로는 ‘다 바꿨다’고 보지 않는다 — 관리자가 역할마다 확인을 눌러야 ✔).
 * 확인한 뒤 담당자를 또 바꿨으면 다시 확인해야 한다.
 */
export function roleStatus(r: IHandoverRole): { ok: boolean; text: string } {
  const empty = !r.people.length;
  if (r.confirmedAt) {
    const later = r.changedAt && Date.parse(r.changedAt) > Date.parse(r.confirmedAt);
    if (later) return { ok: false, text: '⚠ 확인한 뒤 바뀜(다시 확인)' };
    return { ok: true, text: `✔ ${empty ? '비워 둠 ' : ''}확인(${[r.confirmedBy, stamp(r.confirmedAt)].filter((x) => x).join(' ')})` };
  }
  return { ok: false, text: empty ? '⚠ 담당자 없음' : '⚠ 아직 확인 안 함' };
}

interface IRun {
  t: string;
  b?: boolean;
  color?: string;
}

function run(r: IRun): string {
  const pr = (r.b ? '<w:b/>' : '') + (r.color ? `<w:color w:val="${r.color}"/>` : '');
  // 줄바꿈은 <w:br/>로
  const parts = xmlText(r.t).split('\n');
  const body = parts.map((x, i) => (i ? '<w:br/>' : '') + `<w:t xml:space="preserve">${x}</w:t>`).join('');
  return `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}${body}</w:r>`;
}

function para(runs: (IRun | string)[], o: { style?: string; indent?: number; keepNext?: boolean; align?: string } = {}): string {
  const ppr =
    (o.style ? `<w:pStyle w:val="${o.style}"/>` : '') +
    (o.keepNext ? '<w:keepNext/>' : '') +
    (o.indent ? `<w:ind w:left="${o.indent}" w:hanging="240"/>` : '') +
    (o.align ? `<w:jc w:val="${o.align}"/>` : '');
  const rs = runs.map((r) => run(typeof r === 'string' ? { t: r } : r)).join('');
  return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${rs}</w:p>`;
}

const h1 = (t: string): string => para([t], { style: 'Heading1', keepNext: true });
const h2 = (t: string): string => para([t], { style: 'Heading2', keepNext: true });
const bullet = (runs: (IRun | string)[]): string => para(['• ', ...runs], { indent: 480 });
const label = (name: string, value: string): string => para([{ t: `${name}: `, b: true }, value], { indent: 240 });

/** 표: widths는 twip(합 9000 정도), 첫 줄은 머리글 */
function table(widths: number[], rows: (IRun | string)[][][]): string {
  const grid = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('');
  const border = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => `<w:${k} w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>`).join('');
  const trs = rows
    .map((cells, ri) => {
      const tcs = cells
        .map((c, ci) => {
          const shade = ri === 0 ? '<w:shd w:val="clear" w:color="auto" w:fill="EDE7F6"/>' : '';
          const runs = ri === 0 ? c.map((x) => (typeof x === 'string' ? { t: x, b: true } : { ...x, b: true })) : c;
          return `<w:tc><w:tcPr><w:tcW w:w="${widths[ci]}" w:type="dxa"/>${shade}</w:tcPr>${para(runs.length ? runs : [''])}</w:tc>`;
        })
        .join('');
      return `<w:tr>${ri === 0 ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>'}${tcs}</w:tr>`;
    })
    .join('');
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${border}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${trs}</w:tbl>${para([''])}`;
}

function stateText(r: IStepRecord | undefined, docOnly?: boolean): IRun {
  if (!r) return docOnly ? { t: '— 참고(체크 없음)', color: '595959' } : { t: '☐ 아직', color: 'B00020' };
  if (r.state === 'skip') return { t: `➖ 해당 없음 (${r.by} ${stamp(r.at)})`, color: '595959' };
  return { t: `☑ 끝남 (${r.by} ${stamp(r.at)})`, color: '1B5E20' };
}

/**
 * 항목을 묶음 순서대로(번호 = 문서·화면 공통). 화면 체크리스트 항목을 먼저 묶음 순서로 놓고,
 * 문서에만 있는 참고 항목(DOC_ONLY_STEPS)을 그 뒤에 묶음 순서로 놓는다(그래서 화면 번호와 문서 번호가 같음, 2026-12-20)
 */
export function orderedSteps(steps: IYearStep[] = YEAR_STEPS): IYearStep[] {
  const out: IYearStep[] = [];
  for (const doc of [false, true]) for (const g of YEAR_GROUPS) for (const s of steps) if (s.group === g.key && isDocOnly(s) === doc) out.push(s);
  // 묶음을 잘못 적은 항목도 빠지지 않게 맨 뒤에
  for (const s of steps) if (out.indexOf(s) < 0) out.push(s);
  return out;
}

/** word/document.xml 본문 */
export function buildHandoverXml(inp: IHandoverInput): string {
  const steps = orderedSteps(inp.steps || YEAR_STEPS);
  const body: string[] = [];
  body.push(para([`${inp.appName} 관리자 인수인계 문서${inp.test ? ' (테스트)' : ''}`], { style: 'Title' }));
  if (inp.test) body.push(para([{ t: '테스트 주소에서 만든 문서입니다. 체크 기록은 테스트 설정 폴더의 것이라 운영과 다를 수 있습니다.', b: true, color: 'B00020' }]));
  body.push(para([{ t: `${inp.year}학년도 새 학년도 준비`, b: true }]));
  body.push(para([`만든 날: ${stamp(inp.madeAt)} · 만든 사람: ${inp.madeBy} · 앱 버전: ${inp.appVersion}`]));
  body.push(
    para([
      { t: '이 문서는 앱의 ⚙️ 관리 › 새 학년도 체크리스트와 같은 목록으로 만들어집니다. 앱에 기능이 더해지면 목록도 함께 바뀌니, 인계할 때마다 앱에서 새로 내려받으세요. ', color: '595959' },
      { t: '앱 체크리스트 화면에는 항목마다 한 줄 할 일과 꼭 알 점만 보이고, 자세한 방법·필요한 권한·주의점은 모두 이 문서에 있습니다. 화면에 없는 참고 항목(한 번만 하는 일·바뀐 때만 하는 일)은 3장 끝에 있습니다. ', color: '595959' },
      { t: '상태 칸은 내려받은 때의 체크 기록입니다.', color: '595959' }
    ])
  );

  // 1. 한눈에
  body.push(h1('1. 한눈에 보기(순서대로)'));
  const rows: (IRun | string)[][][] = [[['번호'], ['할 일'], ['시기'], ['상태']]];
  steps.forEach((s, i) => {
    const g = YEAR_GROUPS.find((x) => x.key === s.group);
    const doc = isDocOnly(s);
    rows.push([
      [String(i + 1)],
      [s.title + (inp.ready(s) || !s.pendingNote ? '' : ' (화면 만드는 중)') + (doc ? ' (참고 · 화면 체크리스트에는 없음)' : '')],
      [s.when || (g ? g.when : '')],
      [stateText(inp.recs[s.id], doc)]
    ]);
  });
  body.push(table([700, 4300, 1800, 2200], rows));

  // 2. 담당자
  body.push(h1('2. 담당자(문서를 받은 때 기준)'));
  body.push(
    para([
      {
        t: `새 학년도 업무 분장대로 바꾼 뒤(그대로면 바꾸지 않고) 체크리스트의 담당자 표에서 역할마다 ‘이 담당자로 확인’을 누릅니다. 새 담당자 칸은 인계할 때 손으로 적어도 됩니다. 위치: ⚙️ 관리 › 담당자·권한. 명단은 앱 설정 폴더의 ‘${ROLE_RECORD_FILE}’에 저장됩니다(지우거나 이름을 바꾸지 않음).`,
        color: '595959'
      }
    ])
  );
  const rr: (IRun | string)[][][] = [[['역할'], ['지금 담당자'], ['마지막으로 바꾼 때 · 상태'], ['새 담당자']]];
  for (const r of inp.roles) {
    const st = roleStatus(r);
    rr.push([
      [r.role],
      [r.people.length ? r.people.join(', ') : { t: '(없음)', color: 'B00020' }],
      [r.changedAt ? `${stamp(r.changedAt)}${r.changedBy ? ` ${r.changedBy}` : ''}${r.changedThisPrep ? ' (이번 준비 기간)' : ''}` : '바꾼 기록 없음', { t: `\n${st.text}`, color: st.ok ? '1B5E20' : 'B00020' }],
      ['']
    ]);
  }
  if (!inp.roles.length) rr.push([['(담당자 역할 없음)'], [''], [''], ['']]);
  body.push(table([2600, 2200, 2600, 1600], rr));

  // 2. 자세히
  body.push(h1('3. 순서대로 할 일'));
  let lastGroup = '';
  let docStarted = false;
  steps.forEach((s, i) => {
    const doc = isDocOnly(s);
    if (doc && !docStarted) {
      docStarted = true;
      body.push(para([{ t: '▶ 참고 항목(체크리스트 화면에는 없고 이 문서에만 있음. 해당될 때만 합니다)', b: true, color: '5E35B1' }], { keepNext: true }));
    } else if (!doc && s.group !== lastGroup) {
      lastGroup = s.group;
      const g = YEAR_GROUPS.find((x) => x.key === s.group);
      body.push(para([{ t: g ? `▶ ${g.name} (${g.when})` : '▶ 기타', b: true, color: '5E35B1' }], { keepNext: true }));
    }
    body.push(h2(`${i + 1}. ${s.title}`));
    const br = stepBrief(s);
    body.push(label('요약', br.brief));
    if (br.key && br.key.length) {
      body.push(para([{ t: '꼭 알 점: ', b: true }], { indent: 240, keepNext: true }));
      for (const k of br.key) body.push(bullet([k]));
    }
    body.push(label('할 일', s.what));
    body.push(label('위치', s.where));
    if (s.when) body.push(label('시기', s.when));
    if (s.perms) body.push(label('필요한 권한', s.perms));
    if (s.pendingNote && !inp.ready(s)) body.push(label('지금은', s.pendingNote));
    if (s.cautions && s.cautions.length) {
      body.push(para([{ t: '주의: ', b: true }], { indent: 240, keepNext: true }));
      for (const c of s.cautions) body.push(bullet([c]));
    }
    const r = inp.recs[s.id];
    body.push(para([{ t: '상태: ', b: true }, stateText(r, doc)], { indent: 240 }));
    if (r && r.note) body.push(label('메모', r.note));
  });

  // 4. 권한
  body.push(h1('4. 앱 권한(Entra)'));
  body.push(
    para([
      { t: '평소 쓰는 권한은 아래와 같습니다(⚙️ 관리 › 점검·정보에서 있는지 확인). 없으면 Entra 관리 센터 › 앱 등록 › 모든 애플리케이션에서 클라이언트 ID가 b4d31b71-cc7d-41c4-9956-6c987f54624f인 앱(웹 버전이 로그인하는 앱) › API 사용 권한에서 위임 권한을 추가하고 ‘관리자 동의 허용’을 누릅니다.', color: '595959' }
    ])
  );
  const sr: (IRun | string)[][][] = [[['권한'], ['쓰는 곳']]];
  for (const s of inp.scopes) sr.push([[s.scope], [s.why]]);
  if (!inp.scopes.length) sr.push([['(없음)'], ['']]);
  body.push(table([4200, 4800], sr));
  if (inp.extraScopes && inp.extraScopes.length) {
    body.push(para([{ t: '기능을 처음 쓸 때 동의 창이 뜨는 권한', b: true }], { keepNext: true }));
    const er: (IRun | string)[][][] = [[['권한'], ['쓰는 곳']]];
    for (const s of inp.extraScopes) er.push([[s.scope], [s.why]]);
    body.push(table([4200, 4800], er));
  }
  const extra = steps.filter((s) => s.perms && s.id !== 'scopes');
  if (extra.length) {
    body.push(para([{ t: '작업별로 필요한 권한·역할', b: true }], { keepNext: true }));
    for (const s of extra) body.push(bullet([{ t: `${s.title}: `, b: true }, s.perms || '']));
  }

  // 5. 운영 정보
  body.push(h1('5. 앱 운영 정보'));
  for (const f of inp.facts) body.push(label(f.label, f.value));

  // 6. 인계 확인
  body.push(h1('6. 인계 확인'));
  body.push(
    table(
      [2200, 3400, 3400],
      [
        [[''], ['인계자(넘기는 분)'], ['인수자(받는 분)']],
        [['이름'], [''], ['']],
        [['날짜'], [''], ['']],
        [['서명'], [''], ['']]
      ]
    )
  );

  const sect =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<w:body>${body.join('')}${sect}</w:body></w:document>`
  );
}

const FONT = '맑은 고딕';

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${FONT}" w:hAnsi="${FONT}" w:eastAsia="${FONT}" w:cs="${FONT}"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/></w:rPr></w:rPrDefault>` +
  '<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr><w:rPr><w:b/><w:color w:val="4527A0"/><w:sz w:val="36"/><w:szCs w:val="36"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="320" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="4527A0"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="23"/><w:szCs w:val="23"/></w:rPr></w:style>' +
  '</w:styles>';

const CONTENT_TYPES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
  '</Types>';

const ROOT_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
  '</Relationships>';

const DOC_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '</Relationships>';

function coreXml(title: string, by: string, at: Date): string {
  const iso = isNaN(at.getTime()) ? new Date(0).toISOString() : at.toISOString();
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${xmlText(title)}</dc:title><dc:creator>${xmlText(by)}</dc:creator>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${iso.replace(/\.\d+Z$/, 'Z')}</dcterms:created>` +
    '</cp:coreProperties>'
  );
}

/** docx 안 파일들(테스트에서 바로 볼 수 있게 따로) */
export function handoverParts(inp: IHandoverInput): { [path: string]: string } {
  return {
    '[Content_Types].xml': CONTENT_TYPES,
    '_rels/.rels': ROOT_RELS,
    'word/_rels/document.xml.rels': DOC_RELS,
    'word/document.xml': buildHandoverXml(inp),
    'word/styles.xml': STYLES,
    'docProps/core.xml': coreXml(`${inp.appName} 관리자 인수인계 문서(${inp.year}학년도)`, inp.madeBy, inp.madeAt)
  };
}

export function handoverFileName(year: number, at: Date = new Date()): string {
  const p = (n: number): string => (n < 10 ? '0' : '') + n;
  const d = isNaN(at.getTime()) ? '' : ` ${at.getFullYear()}${p(at.getMonth() + 1)}${p(at.getDate())}`;
  return `관리자 인수인계(${year}학년도)${d}.docx`;
}

export async function buildHandoverDocx(inp: IHandoverInput): Promise<Blob> {
  const JSZip = await loadJSZip();
  const zip = new JSZip();
  const parts = handoverParts(inp);
  // [Content_Types].xml을 맨 앞에
  for (const k of Object.keys(parts)) zip.file(k, parts[k]);
  const blob = await zip.generateAsync({ type: 'blob', mimeType: DOCX_TYPE, compression: 'DEFLATE' });
  return blob;
}
