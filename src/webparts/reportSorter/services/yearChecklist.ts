/**
 * 새 학년도 체크리스트 + 인수인계 문서(1.77.0)
 *
 * ⚠️ 이 파일의 YEAR_STEPS 하나가 관리 › '새 학년도 체크리스트' 화면과 '인수인계 문서(Word)'의 내용입니다.
 *    관리자가 다음 관리자에게 알려야 하는 기능(새 학년도에 할 일, 필요한 권한, 주의점)을 더하거나 바꾸면
 *    반드시 여기도 함께 고칩니다(사용자 요청 2026-12-11). id는 체크 기록의 열쇠이므로 한 번 정하면 바꾸지 않습니다.
 *
 * 체크 기록: 앱 설정 폴더 '새 학년도 체크리스트.json'
 *   { v: 1, years: { "2027": { "<항목 id>": { state: 'done' | 'skip', by, email, at, note? } } } }
 */

/** 관리 화면 안으로 가는 길: tab = 관리 탭 key, part = '새 학년도·학생 자료' 안 갈래 key */
export interface IAdminGo {
  tab: string;
  part?: string;
}

export interface IYearStep {
  /** 기록 열쇠(바꾸지 않음) */
  id: string;
  /** 묶음(YEAR_GROUPS의 key) */
  group: string;
  title: string;
  /** 무엇을 하나 */
  what: string;
  /** 앱 안 위치(사람이 읽는 글) */
  where: string;
  /** 관리 화면 안 바로 가기 */
  go?: IAdminGo;
  /** 다른 기능 화면 열기(기능 key) */
  feature?: string;
  /** 그 기능 안 탭(관리자·담당자 전용 탭을 체크리스트가 다루는지 시험에서 확인) */
  featureTab?: string;
  /** 언제 */
  when?: string;
  /** 필요한 권한·역할 */
  perms?: string;
  /** 주의점 */
  cautions?: string[];
  /**
   * 아직 만드는 중인 화면: 이 갈래(part)가 '새 학년도·학생 자료'에 생기면 바로 가기가 저절로 켜진다.
   * 생기기 전에는 이 글(지금 할 수 있는 방법)을 보여 준다.
   */
  pendingNote?: string;
  /** 해당 없을 수 있는 항목(‘해당 없음’ 단추를 보여 줌) */
  optional?: boolean;
}

export const YEAR_GROUPS: { key: string; name: string; when: string }[] = [
  { key: 'prep', name: '준비', when: '12월~2월 초' },
  { key: 'people', name: '선생님·담당자', when: '2월(인사 발표 뒤)' },
  { key: 'accounts', name: 'M365 계정', when: '2월 중순~말' },
  { key: 'roster', name: '명단·수업·시간표', when: '2월 말~3월 첫 주' },
  { key: 'calendar', name: '일정·알림', when: '2월 말~3월 첫 주' },
  { key: 'finish', name: '마무리', when: '3월 첫 주' }
];

export const YEAR_STEPS: IYearStep[] = [
  // ------------------------------------------------------------ 준비
  {
    id: 'handover',
    group: 'prep',
    title: '관리자 정하기와 인수인계',
    what: '새 학년도 관리자를 관리자 목록에 넣고, 이 인수인계 문서를 내려받아 함께 읽습니다. 떠나는 관리자는 새 관리자가 들어온 것을 확인한 뒤 빠집니다.',
    where: '⚙️ 관리 › 담당자·권한 › 관리자 › 바꾸기',
    go: { tab: 'people' },
    when: '12월~2월 초',
    cautions: [
      '관리자는 꼭 학교 계정 목록에서 골라 이메일이 있게 넣습니다(이메일 없는 이름은 관리자로 적용되지 않음).',
      '관리자 목록이 비거나 설정 파일이 깨지면 소스 config.ts의 feedbackEmail(기본 관리자 계정)이 관리자가 됩니다. 그 계정 주인이 학교를 떠나면 소스에서 새 관리자 메일로 바꿔 다시 배포합니다.'
    ]
  },
  {
    id: 'ownership',
    group: 'prep',
    title: '앱 소유권·계정 넘기기',
    what: '앱을 움직이는 계정과 소유권을 새 관리자에게 넘깁니다: 새 관리자에게 Entra 역할(전역 관리자 또는 사용자 관리자·권한 있는 역할 관리자) 주기와 떠나는 분 역할 회수, GitHub 저장소 협력자 추가, Entra 앱 등록 소유자, Teams 관리 센터의 앱(대진고 편의 기능·선생님께 채팅, 각 운영·테스트), SharePoint 사이트 소유자, Power Automate 흐름(예약 알림, 예전 학교 학사력 파일 저장 흐름이 남아 있다면) 공동 소유자, Azure 구독(메일 그룹 자동 실행기가 있는 ‘Azure 구독 1’)의 소유자 역할, 학사력 공유 계정, NEIS 인증키를 발급받은 계정, 학생 대표 비밀번호(앱의 ‘00. 앱 설정/관리자 기록’ 폴더에 저장되어 학생 계정 화면·학적변동 계정에 미리 채워짐. 바꾸려면 학적변동 계정 탭 맨 위 🔑 칸의 ‘바꾸기’).',
    where: '각 관리 센터(GitHub, Entra, Teams 관리 센터, SharePoint, Power Automate, Azure Portal)',
    when: '관리자가 바뀔 때',
    perms: 'Entra·Teams 관리 센터는 전역 관리자(또는 해당 관리자 역할).',
    cautions: [
      '흐름과 저장소는 만든 사람 계정이 없어지면 함께 멈추거나 지워질 수 있습니다. 떠나기 전에 반드시 넘깁니다.',
      'Entra 앱 등록: entra.microsoft.com › Entra ID › 앱 등록 › 모든 애플리케이션 › 이 앱(클라이언트 ID b4d31b71-cc7d-41c4-9956-6c987f54624f, 운영·테스트가 같은 앱) › 소유자 › ‘+ 소유자 추가’로 새 관리자를 넣습니다. 소유자는 늘 2명 이상 둡니다.',
      'Entra 엔터프라이즈 애플리케이션: 같은 이름의 앱 › 소유자에도 새 관리자를 넣어 둡니다.',
      'Power Automate 흐름: ① 떠나는 관리자가 make.powerautomate.com › 내 흐름 › 흐름 이름 › 세부 정보의 ‘소유자’ 칸 ‘편집’으로 새 관리자를 넣습니다(‘실행 전용 사용자’ 칸이 아님). 이미 떠났으면 전역 관리자가 Power Platform 관리 센터에서 넣습니다. ② 새 관리자가 흐름 ‘편집’을 열어 SharePoint·Teams 같은 연결을 모두 자기 계정 연결로 바꾸고 저장합니다. ③ 다음 날 아침 예약 알림이 나가는지 확인합니다. 연결이 떠나는 분 계정으로 남아 있으면 그 계정이 지워질 때 흐름이 멈춥니다.',
      'Azure 구독(메일 그룹 자동 실행기): ① 담당자·권한 탭에서 관리자 명단을 새 관리자로 바꿉니다. ② Azure Portal › 구독 › 액세스 제어(IAM) › ‘역할 할당 추가’ › 권한 있는 관리자 역할 › ‘소유자’로 새 관리자를 넣습니다(2명 이상). ③ 새 관리자가 Teams 앱이나 웹 주소에서 ⚙️ 관리 › 메일 그룹 자동 실행 › ‘실행 권한 맞추기’를 누릅니다. SharePoint 페이지에서는 이 단추가 눌리지 않습니다. 끝난 뒤 안내에 뺀 분 수가 나오는지 봅니다. ④ 그다음 IAM에서 떠나는 분의 소유자 역할을 뺍니다.',
      'Azure 구독의 청구(결제) 담당 계정도 함께 확인합니다. 구독이 사용 중지되면 메일 그룹 자동 실행기(기본 이름 rs-mail-runner)가 멈추고 앱은 PowerShell 명령 안내로 돌아갑니다.',
      'GitHub 저장소는 옮기지 말고 협력자를 더하는 것이 안전합니다. 옮기면 앱 주소(github.io)가 바뀌어 Teams 앱 매니페스트와 Entra 앱의 리디렉션 주소를 모두 고쳐야 합니다.', '학교를 떠나는 관리자의 계정은 위 일을 모두 끝내고 다음 날 예약 알림이 나가는 것까지 확인한 뒤에 역할을 빼고 지웁니다. 지운 뒤에는 흐름 연결을 바꾸기 어렵습니다.'],
    optional: true
  },
  {
    id: 'scopes',
    group: 'prep',
    title: '앱 권한 점검',
    what: '점검·정보 탭의 앱 권한 표에 ❌ 없음이 없는지 봅니다. 새 관리자 계정으로 한 번 열어 보는 것이 좋습니다.',
    where: '⚙️ 관리 › 점검·정보',
    go: { tab: 'check' },
    perms: 'Entra 관리 센터 › 앱 등록 › 이 앱 › API 사용 권한에서 위임 권한 추가 후 ‘관리자 동의 허용’(전역 관리자).',
    cautions: ['권한을 더한 뒤에는 Teams를 완전히 닫았다 다시 열어야 적용됩니다.']
  },
  {
    id: 'files',
    group: 'prep',
    title: '파일 연결 확인(명단·시간표·학적변동)',
    what: '학생·담임 명단 엑셀, 시간표 엑셀, 학적변동 엑셀이 제대로 연결되어 있는지 ‘연결 확인’으로 봅니다. 새 파일을 만들었다면 공유 링크를 새로 넣습니다.',
    where: '⚙️ 관리 › 파일·연결',
    go: { tab: 'files' },
    cautions: ['보통은 같은 파일을 계속 쓰고, 내용만 ‘새 학년도 한 번에 바꾸기’로 바꿉니다. 파일을 새로 만들 필요는 없습니다.']
  },

  {
    id: 'holidays',
    group: 'prep',
    title: '공휴일 표 확인(소스)',
    what: '지도 당번 정하기가 쓰는 공휴일 표(소스 services/holidays.ts)에 새 학년도(3월~다음 해 2월) 공휴일·대체공휴일·선거일이 들어 있는지 봅니다. 없으면 개발을 맡은 분께 더해 달라고 합니다.',
    where: '소스 services/holidays.ts(GitHub 저장소)',
    when: '12월~2월 초',
    cautions: ['학교만 쉬는 날(개교기념일 등)은 소스가 아니라 지도 당번 › 당번 정하기에서 담당자가 ‘없음’으로 고릅니다.']
  },

  // ------------------------------------------------------------ 선생님·담당자
  {
    id: 'teacherM365',
    group: 'people',
    title: '전입·전출 선생님 계정(만들기·라이선스·차단)',
    what: '새로 오신 선생님 계정을 만들고 라이선스(교직원 A3)를 줍니다. 떠나신 선생님은 로그인을 막고, 맡았던 파일·팀 소유권을 다른 분께 넘긴 뒤 학교 방침대로 정리합니다.',
    where: 'Microsoft 365 관리 센터 › 사용자',
    perms: '사용자 관리자 이상 역할.',
    cautions: ['선생님 명단·담임 이메일·담당자 지정이 모두 이 계정을 씁니다. 다른 일보다 먼저 합니다.',
      '새로 오신 선생님(학기 중 채용·기간제 포함)께 학사력 계정이 일정을 공유합니다(학사력 계정으로 Outlook 로그인 › 일정 › 공유, 보기 권한). 공유가 없으면 그 선생님 앱에는 학사력 대신 예비 자료만 나옵니다. 전 교직원 그룹에 공유해 두면 따로 할 일이 없습니다.', '떠나신 선생님이 맡던 담당자 역할이 있으면 ‘담당자 모두 새로 정하기’에서 함께 바꿉니다.']
  },
  {
    id: 'teacherList',
    group: 'people',
    title: '선생님 명단(전입·전출 교사)',
    what: '채팅 보내기·담당자 고르기에 나오는 선생님 명단에서 새로 오신 분을 더하고 떠나신 분을 뺍니다(그룹을 쓰면 그룹 구성원부터 고칩니다).',
    where: '⚙️ 관리 › 선생님 명단',
    go: { tab: 'teachers' }
  },
  {
    id: 'teacherAccounts',
    group: 'people',
    title: '선생님 계정 정보 일괄 반영(성·이름·표시 이름·부서·직함·사무실 전화·사무실·관리자(매니저)·그룹·라이선스)',
    what: "새 업무 분장 엑셀을 올려 M365 계정의 성·이름·표시 이름·부서·직함·사무실 전화·사무실·관리자(매니저)와 그룹·라이선스를 한 번에 바꿉니다. '지금 값을 채운 양식'을 받아 고쳐 올리면 미리 보기로 지금 값과 비교한 뒤 반영하고, 잘못되면 되돌립니다.",
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 선생님 계정(M365)',
    go: { tab: 'newYear', part: 'accounts' },
    perms: '처음 실행 때 Graph 위임 권한 User.ReadWrite.All(그룹·라이선스를 바꾸면 GroupMember.ReadWrite.All·LicenseAssignment.ReadWrite.All도) 동의(전역 관리자가 ‘조직을 대신하여 동의’). 실행하는 계정에 사용자 관리자 이상 역할(그룹·라이선스 바꾸기도 이 역할로 됨). 메일 그룹을 바꾸려면 메일 그룹 자동 실행기의 실행 권한(관리 › 메일 그룹 자동 실행 › 실행 권한 맞추기).',
    cautions: [
      '빈 칸은 그대로, ‘-’는 지우기입니다(표시 이름은 지울 수 없음).',
      '‘관리자(매니저)’ 칸에는 그 선생님의 매니저(윗사람, 예: 부장님)의 학교 메일을 적습니다(Teams·Outlook 조직도에 보임, 앱 관리자나 Microsoft 365 관리자 역할과는 다름). 지금 값 양식에 지금 매니저가 채워져 있고, 빈 칸은 늘 그대로(\'-\'로만 지움)이며 되돌리기도 됩니다. 시험용 테스트 주소에서는 매니저를 바꾸지 않습니다.',
      '표시 이름을 바꾸면 Teams·Outlook과 앱의 선생님 이름이 바뀝니다. 시간표·명단의 이름과 같아야 앱이 그 선생님을 찾으니 꼭 필요할 때만 바꿉니다.',
      '그룹·라이선스 칸은 그 선생님이 가질 전체 목록입니다. 여러 그룹은 쉼표로 이어 적습니다. 목록에서 지운 그룹·라이선스는 빠집니다(동적·역할 그룹, Teams 수업 팀, 그룹으로 받은 라이선스는 앱이 건드리지 않음).',
      '메일 그룹(배포 목록·메일 사용 보안 그룹)은 ⚙️ 관리 › 메일 그룹 자동 실행의 \'반 그룹 말고 바꿔도 되는 메일 그룹\'에 고른 것만 바꿉니다(고르지 않은 메일 그룹을 새로 적으면 미리 보기에서 오류로 알려 주니 Exchange 관리 센터에서 바꿉니다). 반영한 뒤 아래에 나오는 \'📬 선생님 메일 그룹 회원 바꾸기\'의 \'앱에서 바로 바꾸기\'를 누릅니다(되돌리기는 메일 그룹 실행 기록에서). 고르지 않은 메일 그룹은 앱이 바꾸지 않습니다.',
      '라이선스를 빼면 메일·OneDrive 자료가 30일 뒤 지워질 수 있습니다. 떠나신 선생님은 자료를 옮긴 뒤 빼고, 잘못 뺐으면 30일 안에 되돌립니다.',
      'Teams 안에서 동의 창이 안 뜨면 PC 브라우저에서 앱을 열어 실행합니다.'
    ],
    pendingNote: '이 화면은 만드는 중입니다. 생기기 전에는 Microsoft 365 관리 센터 › 사용자에서 한 분씩 고칩니다.'
  },
  {
    id: 'homonyms',
    group: 'people',
    title: '같은 이름 선생님 확인',
    what: '새로 오신 선생님 중 이름이 같은 분이 있으면 시간표·명단의 괄호 이름과 계정을 연결합니다.',
    where: '⚙️ 관리 › 같은 이름 선생님',
    go: { tab: 'homonyms' },
    optional: true
  },
  {
    id: 'subjects',
    group: 'people',
    title: '교과·부서 묶음 고치기',
    what: '받는 선생님 고르기의 교과별·부서별 묶음을 새 학년도 교과·업무 분장에 맞게 고칩니다.',
    where: '⚙️ 관리 › 교과·부서 묶음',
    go: { tab: 'subjects' }
  },
  {
    id: 'trainingDepts',
    group: 'people',
    title: '연수증 제출 부서 정리',
    what: '부서 이름이 바뀌었거나 없어진 부서가 있으면 연수증 제출의 부서·담당자 탭에서 고치거나 숨깁니다.',
    where: '연수증 제출 › ⚙️ 부서·담당자',
    feature: 'training',
    featureTab: 'depts',
    cautions: [
      '3월 1일부터 연수증 제출 화면은 새 학년도 연수로 시작합니다. 지난 학년도 연수는 화면 위 학년도 고르기에서 봅니다.',
      '마감하지 않은 지난 학년도 연수(2월 마감 등)는 새 학년도에도 계속 내고 확인할 수 있습니다. 다 받았으면 담당자에게 마감해 달라고 알립니다.',
      '2월에 학년도 고르기에서 다음 학년도를 골라 신학기 연수를 미리 등록할 수 있습니다. 미리 등록한 연수는 3월에 명단이 바뀌면 열어서 저장해 대상과 예약 독촉을 다시 맞춥니다.'
    ],
    optional: true
  },
  {
    id: 'managers',
    group: 'people',
    title: '담당자 모두 새로 정하기',
    what: '관리자, 수업 변경·시험 감독 안내 담당자, 학적변동 입력 담당자, M365 간편 관리센터 담당자, 지도 당번(경건반·중식·정문) 담당자, 부서별 연수 담당자를 새 업무 분장대로 바꿉니다. 바꾸지 않는 역할도 한 번씩 확인합니다.',
    where: '⚙️ 관리 › 담당자·권한',
    go: { tab: 'people' },
    cautions: [
      '아래 표에서 역할마다 ‘이 담당자로 확인’을 눌러야 끝납니다. 담당자를 바꾼 기록만으로는 확인으로 치지 않습니다.',
      '새로 지정된 담당자에게는 Teams 채팅으로 알림이 갑니다.',
      '연수 담당자에게는 새 학년도 연수를 다시 등록해야 한다고 알려 줍니다(연수는 학년도별로 따로 저장됩니다).'
    ]
  },
  {
    id: 'dutyPool',
    group: 'people',
    title: '지도 당번 선생님 명단',
    what: '경건반·중식·정문 지도 당번을 맡을 선생님 명단을 새 학년도에 맞게 고칩니다.',
    where: '⚙️ 관리 › 지도 당번 선생님',
    go: { tab: 'dutyPool' }
  },

  // ------------------------------------------------------------ M365 계정
  {
    id: 'graduates',
    group: 'accounts',
    title: '졸업생 계정 정리',
    what: '졸업생 계정을 학교 방침대로(일정 기간 뒤 로그인 막기·삭제, 라이선스 회수) 정리합니다. 🧰 M365 간편 관리센터에서 졸업생을 고릅니다(학생 계정 화면이 3학년 반 그룹에서 빼기 전이면 반 그룹 회원 넣기, 뺀 뒤면 ‘주소·학번 목록 붙여 넣기’에 24_* 처럼 입학 연도를 적기). 그다음 로그인 막기 → 유예 기간 → 라이선스 회수·삭제 순서로 정리합니다.',
    where: 'M365 간편 관리센터 › 계정 바꾸기',
    feature: 'm365',
    featureTab: 'change',
    perms: '실행 때 User.ReadWrite.All·GroupMember.ReadWrite.All·Group.ReadWrite.All·LicenseAssignment.ReadWrite.All·User-PasswordProfile.ReadWrite.All·RoleManagement.Read.Directory 동의(처음 한 번은 전역 관리자). 실행 계정에 사용자 관리자 이상 역할.',
    cautions: [
      '신입생 라이선스가 모자라면 졸업생 라이선스를 먼저 회수합니다.',
      '지우기 전에 학생에게 OneDrive 자료를 옮기도록 미리 안내합니다. 지운 계정은 관리센터 기록에서 30일 안에만 되살릴 수 있습니다. 잠시 못 쓰게만 하려면 로그인 막기를 씁니다.',
      '여러 명이면 한 명 먼저 해 보고 모두 바꿉니다. 삭제는 계정 수를 적어야 실행됩니다.',
      '관리센터 기록은 최근 20번만 남습니다. 지운 계정을 앱에서 되살리려면 그 기록이 밀려나기 전(30일 안)에 해야 하고, 밀려났으면 Microsoft 365 관리 센터 › 삭제된 사용자에서 되살립니다.'
    ],
    optional: true
  },
  {
    id: 'staffM365',
    group: 'accounts',
    title: '오신·떠나신 교직원 계정',
    what: '새로 오신 교직원 계정을 만들고(라이선스·부서 그룹·관리자 함께), 떠나신 분 계정은 로그인 막기·라이선스 회수·그룹 빼기 뒤 학교 방침대로 지웁니다. 부서가 바뀐 분은 부서 그룹과 연락처(부서·직함·사무실 전화)를 함께 고칩니다. 간편 관리센터 › 계정 만들기는 성·이름(성 빼고)·표시 이름·계정 주소에 부서·직함·사무실·사무실 전화까지 적어 만들 수 있고(표시 이름을 비우면 성+이름), 엑셀에서 머리글 줄과 함께 붙여 넣으면 머리글대로 읽습니다.',
    where: 'M365 간편 관리센터 › 계정 만들기',
    feature: 'm365',
    featureTab: 'newUser',
    perms: '졸업생 계정 정리와 같습니다.',
    cautions: [
      '임시 비밀번호는 만들 때 창에서 한 번만 보이고 앱에 남지 않습니다. 엑셀로 받았다면 전달한 뒤 지웁니다.',
      '관리자 역할이 있는 계정·내 계정·학교 서버 동기화 계정은 앱이 비밀번호·로그인·삭제를 막습니다. 그런 계정은 Microsoft 365 관리 센터에서 바꿉니다.',
      '메일 그룹(배포 목록)은 Microsoft가 Graph로 회원을 바꾸지 못하게 막아 두어, 미리 보기 아래 ‘📬 메일 그룹 회원 바꾸기’의 ‘앱에서 바로 바꾸기’(메일 그룹 자동 실행기)로 따로 바꿉니다. 실행기가 없거나, 반 그룹 주소 모양도 아니고 메일 그룹 자동 실행에서 허용한 그룹도 아니면 PowerShell 명령을 씁니다.',
      'M365 간편 관리센터 담당자를 두었다면 그 계정에도 사용자 관리자 등 역할이 있어야 실제로 바뀝니다. 앱 담당자 지정은 화면을 보이게만 하고, 실제 권한은 Microsoft Entra 역할입니다.',
      '담당자가 바뀌거나 떠나면 앱 담당자에서 빼는 것과 별도로 Microsoft Entra 관리 센터에서 그 계정의 관리자 역할을 직접 회수합니다.',
      '비상용 전역 관리자 계정은 앱에서 건드리지 않습니다(앱도 관리자 역할 계정을 보호합니다).',
      '떠나신 분이 혼자 소유자인 팀·그룹은 지우기 전에 다른 선생님을 소유자로 넣고, 앱 설정의 담임·담당자 명단에서도 바꿉니다.',
      'PowerShell 명령으로 할 때는 Exchange 관리자 역할과 PC의 ExchangeOnlineManagement 모듈이 필요합니다. 자동 실행기로 할 때는 그 계정에 실행기 실행 권한(관리 › 메일 그룹 자동 실행 › 실행 권한)만 있으면 됩니다.',
      "관리센터 기록은 '00. 앱 설정/관리자 기록' 폴더에 있고, 앱이 이 폴더를 관리자·담당자만 편집하게 맞춥니다. 관리자·담당자를 바꾼 뒤에는 SharePoint 사이트 소유자인 관리자가 관리센터를 한 번 열어야 폴더 권한이 새 명단으로 바뀝니다."
    ],
    optional: true
  },

  {
    id: 'mailRunner',
    group: 'accounts',
    title: '메일 그룹 자동 실행기 확인(반 메일 그룹 넣기·빼기)',
    what: '반 그룹(110@·201@ 같은 메일 그룹·배포 목록)은 Microsoft가 웹 앱에서 회원을 바꾸지 못하게 막아 두어, 학교 Azure 구독의 작은 실행기(Azure Automation, Exchange Online 관리 ID)가 대신 바꿉니다. 학생 계정 전환·선생님 계정·간편 관리센터·학적변동 계정 화면의 ‘앱에서 바로 바꾸기’가 이 실행기를 씁니다(선생님 부서·업무 메일 그룹은 ‘반 그룹 말고 바꿔도 되는 메일 그룹’에 고른 것만). 학생 계정 전환 전에 ‘시험 실행’으로 연결을 확인하고, 담당자를 바꿨으면 ‘실행 권한 맞추기’를 누릅니다. 처음 한 번은 ‘자동 실행기 만들기’로 만듭니다(단계를 앱이 차례로 함).',
    where: '⚙️ 관리 › 메일 그룹 자동 실행',
    go: { tab: 'mailRunner' },
    when: '학생 계정 전환 전(2월), 담당자가 바뀔 때',
    perms: '만들 때: Azure 구독 소유자 + 전역 관리자(Azure Service Management user_impersonation, AppRoleAssignment.ReadWrite.All·Application.Read.All·RoleManagement.ReadWrite.Directory 동의). 실행할 때: 실행기의 Azure ‘Automation Operator’ 역할(실행 권한 맞추기로 관리자·간편 관리센터 담당자에게 줌).',
    cautions: [
      '실행기는 반 그룹 주소 모양에 맞는 메일 그룹(배포 목록)·메일 사용 보안 그룹과, 같은 화면 \'반 그룹 말고 바꿔도 되는 메일 그룹\'에 고른 그룹(Automation 변수 RsGroupAllow)의 회원 넣기·빼기만 합니다. 고르지 않은 그룹은 파일·팀 권한에 쓰일 수 있어 자동으로 바꾸지 않습니다(학생 화면은 PowerShell 명령, 선생님 화면은 미리 보기 오류와 Exchange 관리 센터로 안내).',
      '선생님 부서·업무 메일 그룹을 선생님 계정 화면에서 바꾸려면 그 그룹을 \'그룹 고르기\'로 골라 \'저장\'합니다(구독 소유자만, 이때 최신 실행 프로그램(1.95.0부터 v5)이 함께 올라감). ‘다시 설정하기’는 실행기에 저장된 허용 그룹을 그대로 둡니다. 새 그룹이 생기거나 그룹 주소가 바뀌면 다시 고릅니다. 메일 사용 보안 그룹은 꼭 필요한 것만 고릅니다.',
      '간편 관리센터 › 그룹 만들기의 메일 그룹·메일 사용 보안 그룹도 이 실행기가 만들고 처음 회원을 넣습니다(실행기 v5부터, 예전 실행기면 구독 소유자가 ‘다시 설정하기’를 한 번 누름). 앱이 만든 그룹에는 Exchange 표시(CustomAttribute15 = report-sorter)가 붙고, 되돌리면 넣은 회원을 빼고 만든 그룹을 지웁니다(이 표시가 있고, 만든 지 7일 안이며, 그 뒤 다른 회원이 없을 때만). 넣기에 실패한 처음 회원은 24시간 안에 결과의 ‘실패한 것만 다시’로 넣고, 그 뒤 회원 관리는 허용 그룹에 고르거나 Exchange 관리 센터에서 합니다. admin·postmaster 같은 관리용 주소는 만들 수 없습니다. 간편 관리센터 ‘그룹 회원 빼기’ 탭에서 그룹을 골라 회원을 골라 뺄 수 있습니다(계정 바꾸기 미리 보기로 넘어감). 앱으로 만든 메일 사용 보안 그룹에는 만든 날 바로 사이트·팀 권한을 주지 말고, 처음 회원이 맞는지 확인한 다음 날부터 줍니다.',
      '실행기의 관리 ID에는 Exchange.ManageAsApp 권한과 Exchange 관리자 역할이 있습니다. Entra 관리 센터 › 역할에서 이 관리 ID(rs-mail-runner)의 역할을 지우면 실행기가 멈춥니다.',
      '처음 만든 뒤 Exchange 권한이 퍼지는 데 길면 1시간 걸립니다. ‘시험 실행’이 실패하면 한 시간쯤 뒤 다시 해 봅니다.',
      '모든 실행은 ‘00. 앱 설정/관리자 기록/메일 그룹 실행 기록.json’에 남고, 같은 화면의 실행 기록에서 실제로 바뀐 것만 되돌릴 수 있습니다.',
      'Azure Automation은 한 달 500분까지 무료라 학교 사용량이면 비용이 거의 없습니다. 구독이 만료·사용 중지되면 실행기가 멈추고 앱은 PowerShell 명령 안내로 돌아갑니다.',
      '앱이 고정해 쓰는 Exchange 모듈 버전(ExchangeOnlineManagement 3.5.0)을 Azure Portal에서 바꾸지 않습니다(다른 버전은 Automation에서 연결 오류가 보고됨).',
      '실행기는 정해 둔 반 그룹 주소 모양(기본 ^[0-9]{3,4}@, Automation 변수 RsGroupPattern)에 맞는 메일 그룹과 학교 도메인 계정만 바꿉니다. 반 그룹 주소 규칙이 바뀌면 ‘다시 설정하기’의 자세한 설정에서 고칩니다(구독 소유자만 바꿀 수 있음).',
      '설정을 마치면 ‘시험 실행’ 뒤에 학생 한 명을 실제로 넣고 빼 보며(간편 관리센터) 확인하고, 실행 기록에서 되돌려 봅니다.',
      '구독 종류를 확인합니다. 무료 체험 구독은 30일 뒤 멈추니 종량제(사용한 만큼 지불)로 바꿔 둡니다. 구독 소유자 계정에는 다단계 인증(MFA)을 켜 둡니다.',
      '구독·리소스 그룹의 소유자·기여자는 실행기를 고쳐 Exchange 관리자 권한을 쓸 수 있으니, 꼭 필요한 분만 Azure 역할을 갖게 합니다.',
      '담당자를 빼거나 바꾸면 ‘실행 권한 맞추기’를 꼭 다시 눌러 빠진 분의 실행 권한을 뺍니다(누르기 전까지 남아 있음).',
      '설정·기록 파일을 관리자·담당자가 아닌 분이 고치면 앱이 실행·되돌리기를 멈춥니다. 설정은 ‘다시 설정하기’로 다시 저장하고, 기록은 확인한 뒤 ‘기록 새로 시작’을 누릅니다.',
      '설정할 때 받은 Microsoft 365 권한 동의(AppRoleAssignment.ReadWrite.All 등)는 실행기를 만든 뒤 필요 없으면 Entra 관리 센터 › 엔터프라이즈 앱 › 권한에서 지워도 됩니다(다시 설정할 때 다시 동의).'
    ]
  },
  {
    id: 'studentMove',
    group: 'accounts',
    title: '재학생 계정 학년 전환(반 그룹 이동·계정 주소 변경)',
    what: '진급한 학생의 반 그룹(1-1~3-10)을 새 반으로 옮기고, 계정 주소를 양식의 \'새 계정\' 칸대로(비우면 새 학년도 학번 규칙으로) 바꿉니다. 반이 바뀐 학생의 표시 이름·성 속 학번·\'N학년 N반 N번\'과 반 부서도 새 값으로 고칩니다. 필요하면 대표 비밀번호로 초기화합니다. 바꾸기 전과 끝난 뒤에 \'지금 학생 명단을 채운 양식\'으로 학번·계정·반 그룹·라이선스를 엑셀로 받아 확인·배부합니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 학생 계정(M365)',
    go: { tab: 'newYear', part: 'students' },
    perms: '실행 때 User.ReadWrite.All·GroupMember.ReadWrite.All·LicenseAssignment.ReadWrite.All·User-PasswordProfile.ReadWrite.All 동의(처음 한 번은 전역 관리자). 실행 계정에 사용자 관리자 이상 역할.',
    cautions: [
      '\'지금 학생 명단을 채운 양식\'으로 받은 엑셀의 첫 시트(올리기 양식)에 새 학년·반·번호를 채우고 졸업생 줄을 지운 뒤, 신입생 줄(성·이름(성 빼고)·표시 이름)을 더해 그대로 끌어다 놓아 올리면 됩니다. 빈 양식은 같은 줄의 \'빈 양식\'으로 받습니다. 양식에는 따로 \'이름\' 칸이 없고, 앱이 성·이름(성 빼고)이나 표시 이름으로 학생 이름을 알아봅니다.',
      '계정 주소는 양식의 \'새 계정\' 칸으로 정합니다. 받은 양식에는 지금 주소가 들어 있어 그대로 두면 바꾸지 않고, 새 학년도 주소(예: 27_20305@)를 적거나 칸을 비우면(앱이 {학년도 뒤 두 자리}_{학번} 규칙으로 정함) 그 주소로 바꿉니다. 앱이 학생 계정으로 알아보도록 숫자 학번 모양(27_20305 또는 20305)이어야 합니다.',
      '표시 이름이 [1학년 1반 1번]이름 모양인 학교는 앱이 알아보고, 반이 바뀐 학생의 표시 이름·성([1학년 1반])을 새 반으로 고치며 새 계정도 같은 모양으로 만듭니다(미리 보기 \'새 계정 표시 이름\'에서 바꿀 수 있음). 주소를 그대로 두는 학생은 표시 이름 속 학번은 그대로 둡니다.',
      '양식 받기 옆 \'지금 값 채울 그룹\'에서 그룹을 고르면 그 그룹 학생만 받습니다. 이 양식(시트 이름에 \'일부\')을 올리면 일부 학생 명단으로 읽어 명단에 없는 학생은 반 그룹에서 빼지 않습니다(미리 보기의 \'일부 학생 명단으로 읽기\'로 바꿀 수 있음). 선생님 계정 정보 양식도 같은 방법으로 그룹 선생님만 받을 수 있습니다.',
      '라이선스를 그룹으로 주는 학교: 양식의 \'라이선스\' 칸에는 직접 받은 라이선스만 채워지고, 그룹으로 받은 것은 \'참고\' 칸에 보이며 앱이 넣거나 빼지 않습니다. 5단계 \'새 계정 라이선스\'는 \'넣지 않음\'으로 둡니다(앱이 그룹 라이선스 학교로 보면 기본값). 라이선스를 주는 그룹이 반 그룹이 아니면 새 계정 줄의 \'추가 그룹\' 칸에 그 그룹을 적고(동적 그룹은 규칙으로 자동), 반 그룹이 라이선스를 준다면 새 반 그룹에도 같은 라이선스를 걸어 두세요(미리 보기에 알림).',
      '새 학년도 학생 명단에 \'지난 학번\' 또는 \'지난 계정\' 열을 넣으면 가장 정확합니다(받은 명단에는 이미 채워져 있음). 이름으로만 찾은 학생은 기본으로 바꾸지 않습니다.',
      '한 명 먼저 바꿔 새 주소 로그인·옛 주소 메일을 확인한 뒤 모두 바꿉니다. 기록에서 되돌릴 수 있습니다(비밀번호 초기화는 되돌릴 수 없음).',
      '계정 주소를 바꾸면 학생 OneDrive 주소가 바뀌어 예전 공유 링크가 끊기고, 기기·Authenticator는 새 주소로 다시 로그인해야 합니다. 반영에 몇 시간 걸립니다.',
      '반 그룹이 Teams 팀이면 새 학생이 작년 게시물·과제를 보게 되니 새 학년도 팀을 만들어 고릅니다.',
      '반 그룹은 이름(1학년 1반)이나 메일 주소 앞 세 자리(110@ = 1학년 10반)로 찾습니다. 메일 그룹(배포 목록)은 Microsoft가 웹 앱에서 회원을 바꾸지 못하게 막아 두어, \'모두 바꾸기\'가 끝난 뒤 미리 보기 아래 \'📬 메일 그룹 회원 바꾸기\'의 \'앱에서 바로 바꾸기\'(메일 그룹 자동 실행기)를 누릅니다. 주소를 바꾼 학생은 Exchange에 퍼지는 데 30분쯤 걸려 \'찾을 수 없음\' 실패가 나오면 조금 뒤 \'실패한 것만 다시\'를 누릅니다. 실행기가 없으면 \'📜 메일 그룹 명령 파일 받기\'로 받은 PowerShell 파일을 Exchange 관리자 계정으로 실행합니다(-Undo를 붙이면 되돌림).',
      '양식의 \'성\'·\'이름(성 빼고)\'·\'표시 이름\'·\'직함\'·\'부서\'·\'사무실\'·\'사무실 전화\' 칸은 적은 학생만 그 값으로 바꿉니다(비우면 그대로, 표시 이름·부서는 앱이 정한 값). \'-\'를 적으면 그 칸을 지웁니다(표시 이름 제외). 표시 이름에는 명단 이름이 그대로 들어가야 하고(아니면 바꾸지 않음), 주소를 바꾸는 학생의 부서 칸이 옛 반 그대로면 새 반으로 바꿉니다. 미리 보기 \'계정 정보 바꾸기\'에서 바뀌는 값을 확인하고, 기록에서 되돌릴 수 있습니다.',
      '양식의 \'관리자(매니저)\' 칸에는 학생의 매니저(담임 선생님) 학교 메일을 적습니다(비우면 그대로, \'-\'는 지우기, 새 계정은 만든 뒤 정함). 새 학년도에 담임이 바뀌면 이 칸도 새 담임으로 고쳐 올립니다.',
      '새로 만드는 계정(학생 계정, 간편 관리센터·학적변동 계정 만들기 포함)에는 사용 위치와 연락처 \'국가 또는 지역\'이 모두 대한민국으로 들어갑니다. 이미 있는 계정은 바꾸지 않습니다.',
      '양식의 \'추가 그룹\' 칸에 동아리·방과후 등 더 넣을 그룹을 쉼표로 여러 개 적으면 반 그룹에 더해 그 그룹들에도 넣습니다(넣기만 하고 그 그룹의 다른 회원은 빼지 않음). 메일 그룹은 반 그룹 모양이거나 메일 그룹 자동 실행에서 허용한 그룹이면 위의 \'📬 메일 그룹 회원 바꾸기\'로 함께 넣고, 아니면 명령 파일로 넣습니다. 보안 그룹은 파일·팀 권한도 함께 받으니 미리 보기 알림을 확인합니다.',
      '양식의 \'라이선스\' 칸을 적은 학생은 적은 라이선스만 남깁니다(\'없음\'이면 직접 받은 것을 모두 회수, 비우면 그대로). 그룹으로 받은 라이선스는 앱이 넣거나 빼지 않습니다. 모자라면 미리 보기에 알림이 나옵니다.',
      'School Data Sync로 계정을 맞추는 학교는 이 화면을 쓰지 않습니다.',
      '학생 계정을 먼저 바꾸고, 그다음 \'새 학년도 한 번에 바꾸기\'로 명단을 바꿉니다.'
    ]
  },
  {
    id: 'studentNew',
    group: 'accounts',
    title: '신입생 계정 만들기',
    what: '신입생 명단으로 학생 계정(주소 {학년도2자리}_{학번5자리}@학교 도메인), 라이선스, 반 그룹을 한 번에 만듭니다. 처음 비밀번호는 학교 대표 비밀번호이고 첫 로그인 때 바꾸게 합니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 학생 계정(M365)',
    go: { tab: 'newYear', part: 'students' },
    perms: '재학생 계정 학년 전환과 같습니다.',
    cautions: [
      '재학생 전환과 같은 화면·같은 실행에서 함께 합니다. 한 명 먼저 만들어 보고 로그인되는지 확인한 뒤 나머지를 만듭니다.',
      '대표 비밀번호는 ‘00. 앱 설정/관리자 기록’ 폴더(관리자·담당자만 편집)에 저장해 두면 다음부터 미리 채워집니다. 해마다 바꾸려면 새 값을 적고 ‘대표 비밀번호로 저장’을 고릅니다. 주소는 학번으로 짐작할 수 있어 배부 직전(개학 전날·당일)에 만드는 것이 좋습니다.',
      '남은 학생용 라이선스가 신입생 수보다 적으면 졸업생 라이선스를 먼저 회수합니다.',
      '3월 이후 전입생·편입생은 학적변동 기능에 기록하면 🧰 M365 간편 관리센터 › 🔄 학적변동 계정에 저절로 떠서 그곳에서 만듭니다.'
    ]
  },
  {
    id: 'enrollAccounts',
    group: 'accounts',
    title: '학적변동 학생 계정(전입·전출·자퇴·휴학)',
    what: '학적변동 기능에 기록된 학생을 학교 계정과 견주어 할 일을 보여 줍니다. 전입·편입·재입학은 계정 주소({학년도2자리}_{학번})·반 그룹·학생 라이선스·대표 비밀번호를 채워 만들고, 전출·자퇴는 로그인 막기·라이선스 회수 뒤 30일이 지나면 삭제, 휴학은 로그인만 막습니다. 학적변동이 기록되면 관리센터 담당자(없으면 관리자)에게 1:1 채팅이 가고, 관리자·담당자의 처음 화면 맨 위에 할 일 칸이 뜹니다. ‘학생 명단과 맞춰 보기’로 기록하지 않은 경우도 찾습니다.',
    where: 'M365 간편 관리센터 › 🔄 학적변동 계정',
    feature: 'm365',
    featureTab: 'enroll',
    when: '학기 중 학적변동이 있을 때마다, 새 학년도에는 학생 계정 전환을 마친 뒤 명단 맞춰 보기 한 번',
    perms: '졸업생 계정 정리와 같습니다.',
    cautions: [
      '새 학년도 학생 명단이 바뀌기 전(학생 계정 전환 전)에는 명단 맞춰 보기가 많이 어긋나 보입니다. 학생 계정 전환을 먼저 합니다.',
      '위 목록에서 학생을 고르면 아래 칸이 채워집니다(만들기는 이름·계정 아이디·반 그룹·라이선스·비밀번호, 막기·삭제는 그 자리에서 미리 보기 뒤 실행). 막기·삭제는 기록·되돌리기에서 되돌릴 수 있습니다.',
      'Microsoft 365 관리 센터에서 직접 처리했거나 해당이 없는 줄은 ‘이미 처리함’을 체크하면 할 일에서 빠집니다(표시는 ‘관리자 기록’ 폴더에 저장, 지우면 다시 할 일).',
      '학교 대표 비밀번호는 이 탭 맨 위 🔑 칸에서 학년도마다 바꿔 저장합니다. 학생마다 다르게 하려면 ‘직접 입력’을 고릅니다. ‘첫 로그인 때 바꾸게 하기’는 기본으로 켜져 있습니다.',
      '반 그룹이 메일 그룹(배포 목록)이면 Microsoft가 Graph로 회원을 바꾸지 못하게 막아 두어, 메일 그룹 자동 실행기가 설정돼 있으면 계정을 만든 직후 앱이 실행기로 바로 넣습니다(새 계정이 Exchange에 퍼질 때까지 몇 분 기다렸다 다시 넣어 봄). 그래도 안 들어가면 그 학생이 ‘반 그룹 넣기’로 남아 ‘앱에서 바로 바꾸기’를 다시 누르면 됩니다. 실행기가 없으면 Microsoft 365 관리 센터 › 활성 사용자 › 학생 › 그룹 관리 › 멤버십 할당에서 넣은 뒤 ‘넣었는지 다시 확인’을 누릅니다.',
      '처리 끝난 줄은 기본으로 숨겨지고, 목록 위 ‘처리한 것도 보기’를 켜면 흐리게 함께 보입니다.',
      '새 학년도(3월)가 되면 지난 학년도 기록 가운데 로그인 막기·삭제가 남은 줄이 ‘지난 ○○학년도’ 표시로 함께 보입니다. 그래서 지난 학년도 학적변동 시트는 지우지 말고 두세요(두 해 전 시트는 읽지 않으니, 그때 남은 계정은 ‘학생 명단과 맞춰 보기’의 명단에 없는 계정으로 찾습니다).',
      '학적변동 엑셀의 학번이 5자리(학년1+반2+번호2)가 아니면 계정을 만들지 않고 확인 필요로 보입니다.',
      '전입생 계정 만들기 칸의 성·이름(성 빼고)은 명단 이름으로 미리 나눠 채웁니다(첫 글자를 성으로, 남궁·황보 같은 두 글자 성은 목록대로, 그 밖의 4글자 이름은 비워 둠). 만들기 전에 성·이름·표시 이름이 맞는지 확인하세요.'
    ],
    optional: true
  },
  // ------------------------------------------------------------ 명단·수업·시간표
  {
    id: 'enrollSheet',
    group: 'roster',
    title: '학적변동 엑셀 새 학년도 시트',
    what: "학적변동 엑셀에 'NNNN학년도 학적변동' 시트를 새로 만들고(지난 시트 복사 후 입력 칸 비우기), 오른쪽 ‘기초 설정’의 학급별 학년초 인원을 새로 적습니다.",
    where: '학적변동 엑셀(⚙️ 관리 › 파일·연결에서 파일 열기)',
    go: { tab: 'files' },
    when: '3월 1일 전',
    cautions: [
      '우리 반 화면은 그 학년도 이름의 시트만 읽습니다. 지난 학년도 시트는 지우지 말고 그대로 둡니다.',
      "현황 시트에 '조회 시트' 칸이 있으면 새 시트 이름으로 바꿉니다."
    ]
  },
  {
    id: 'rosterHomeroom',
    group: 'roster',
    title: '담임 명단 바꾸기',
    what: '새 담임 명단(학년·반·담임·담임 이메일)을 올립니다. 담임이 비담임이 되거나 비담임이 담임이 되는 경우도 이 명단으로 정리됩니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 새 학년도 한 번에 바꾸기',
    go: { tab: 'newYear', part: 'year' },
    when: '3월 1일 전후',
    cautions: ['담임 이메일은 학교 계정 목록에 있는 주소여야 담임 알림·우리 반 화면이 맞게 갑니다.', '빈 양식은 같은 화면의 ‘📥 빈 양식 받기’에 있습니다.']
  },
  {
    id: 'rosterStudents',
    group: 'roster',
    title: '학생 명단 바꾸기',
    what: '새 학년도 학생 명단(학년·반·번호·이름·계정)을 올립니다. 학생 계정을 먼저 만들거나 바꾼 뒤 올리면 계정 열이 맞습니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 새 학년도 한 번에 바꾸기',
    go: { tab: 'newYear', part: 'year' },
    cautions: ['검사에서 학번·계정·반 번호 중복이 나오면 고친 뒤 다시 올립니다.', '바꾸기 전 파일은 보관 폴더에 남고 ‘되돌리기’로 돌아갈 수 있습니다.']
  },
  {
    id: 'rosterCourses',
    group: 'roster',
    title: '수업 이동반 편성·학생 편성 현황',
    what: '이동반 편성 표와 나이스 학생편성현황 파일을 함께 올립니다(수업·분반 조회, 우리 반 수강 선생님이 씁니다).',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 새 학년도 한 번에 바꾸기',
    go: { tab: 'newYear', part: 'year' },
    cautions: ['2학기에 선택 과목이 바뀌면 이 두 파일만 다시 올립니다(학기 중 다시 올리기 › 수업·시간표·명단 바꾸러 가기).']
  },
  {
    id: 'rosterTimetable',
    group: 'roster',
    title: '시간표(교사·반별, 담임 시간표) 바꾸기',
    what: '새 학년도 시간표 엑셀(교사·학급 격자)을 올립니다. 시간표 확인·우리 반 시간표·수업 변경이 이 파일을 씁니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 새 학년도 한 번에 바꾸기',
    go: { tab: 'newYear', part: 'year' }
  },
  {
    id: 'clubs',
    group: 'roster',
    title: '동아리 명단',
    what: '새 학년도 동아리 편성 명단을 올립니다(우리 반 학생 화면에 보입니다).',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 새 학년도 한 번에 바꾸기(또는 학기 중 다시 올리기)',
    go: { tab: 'newYear', part: 'year' }
  },
  {
    id: 'studentDetails',
    group: 'roster',
    title: '우리 반 학생 상세 정보(생년월일·연락처)',
    what: '반별 학생 상세 정보(생년월일·전화 등)를 올립니다. 이 정보는 명단 엑셀이 아니라 반별 ‘학생 상세 정보’ 파일로 따로 저장됩니다. ‘👤 학생 몇 명만 올리기’에서 ‘빈 양식 내려받기’ 양식의 ‘학생’ 시트에 적어 올립니다(학년 초에는 전체 학생, 학기 중에는 바뀐 학생만).',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기 › 👤 학생 몇 명만 올리기',
    go: { tab: 'newYear', part: 'myclass' },
    cautions: [
      '개인정보입니다. 올린 원본 파일은 PC에서 지우고, 다른 곳에 공유하지 않습니다.',
      '파일에 적은 학생만 새로 넣거나 고치고, 적지 않은 학생은 그대로 남습니다(빠지는 학생 없음). 비워 둔 칸은 지금 값을 지우지 않습니다.',
      '학기 중 전입생이 오면 같은 양식의 ‘학생’·‘수강’(선택 과목)·‘동아리’ 시트에 그 학생만 적어 한 번에 올립니다. 반 학생 목록(전입·전출) 자체는 학적변동 엑셀에 적으면 자동 반영됩니다.',
      '수강은 학교 명단 엑셀의 학생편성현황 시트에서 그 학생 줄만 바꾸고 보관본을 남깁니다. 되돌리기는 ‘새 학년도 한 번에 바꾸기’ 화면 맨 위의 ‘바꾸기 전으로 되돌리기’입니다.'
    ]
  },
  {
    id: 'homeroomPw',
    group: 'roster',
    title: '담임 비밀번호 권한 맞추기',
    what: '담임이 우리 반 학생 비밀번호를 초기화할 수 있게, 새 담임 명단에 맞춰 반별 권한을 맞춥니다. ‘🔑 담임 비밀번호 권한’ › ‘지금 상태 확인하기’ › ‘권한 맞추기’ 순서입니다.',
    where: '⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기 › 🔑 담임 비밀번호 권한',
    go: { tab: 'newYear', part: 'myclass' },
    when: '담임 명단을 바꾼 그날 바로',
    perms: '누르는 사람이 전역 관리자 또는 권한 있는 역할 관리자여야 합니다(매번). 처음 한 번 AdministrativeUnit.ReadWrite.All·RoleManagement.ReadWrite.Directory 동의. 담임이 쓰는 User-PasswordProfile.ReadWrite.All은 전역 관리자가 조직을 대신해 미리 동의합니다.',
    cautions: ['맞추기 전까지는 지난 담임에게 옛 반 학생 권한이 남아 있습니다. 명단을 바꾼 날 꼭 합니다.', '학기 중에 담임이 바뀌거나 전입생이 오면 다시 눌러 맞춥니다.', '명단의 학생 계정은 로그인 주소(UPN)여야 합니다. 학생 계정 주소를 바꿨다면 학생 명단도 새 주소로 올린 뒤 맞춥니다.']
  },

  // ------------------------------------------------------------ 일정·알림
  {
    id: 'academicCal',
    group: 'calendar',
    title: '학사력 일정 넣기',
    what: 'NEIS 학사일정이나 학사일정 엑셀로 학교 학사력(공유 일정 계정)에 한 해 일정을 한 번에 넣습니다. 미리 보기에서 이미 있는 일정은 빠집니다.',
    where: '⚙️ 관리 › 학사력 일정 넣기',
    go: { tab: 'academic' },
    perms: 'Graph 위임 권한 Calendars.ReadWrite.Shared(Entra에 추가·관리자 동의). 넣는 사람에게 학사력 캘린더 편집 권한. 같은 권한으로 모든 선생님 앱이 학사력을 바로 읽으므로 학사력 계정이 전 교직원에게 일정을 공유해야 합니다(읽는 분은 보기 권한).',
    cautions: ['학사력은 학부모에게도 공개됩니다. 미리 보기를 꼼꼼히 확인합니다.', '잘못 넣었으면 넣은 기록에서 되돌리기(앱이 넣은 일정만 지움)를 씁니다.',
      '학생 이름·상담·징계처럼 개인정보가 든 일정은 학사력에 넣지 않거나 비공개로 표시합니다(비공개 일정은 앱·아침 채팅에 나오지 않음).',
      '학사력 계정을 누가 관리하는지와 비밀번호를 보관한 곳을 인수인계 문서에 적습니다(비밀번호 자체는 적지 않습니다).']
  },
  {
    id: 'neisCal',
    group: 'calendar',
    title: 'NEIS 학사일정·급식, 학교 일정 연결 확인',
    what: 'NEIS 인증키 ‘연결 확인’과 학교 학사력 ‘바로 읽기 확인’을 눌러 봅니다. 학사력은 학사력 계정을 바로 읽고, 안 될 때만 예비 게시 주소나 학사력 파일을 씁니다. 휴업일이 당번 없음으로, 급식이 오늘 한눈에 들어갑니다.',
    where: '⚙️ 관리 › 파일·연결(NEIS 학사일정·급식 연결, 학교 학사력)',
    go: { tab: 'files' }
  },
  {
    id: 'channels',
    group: 'calendar',
    title: '알림 채널·예약 알림 확인',
    what: '학적변동 알림 채널, 시험 감독 알림 채널, 오늘 예약 알림(Power Automate 흐름)이 새 학년도 팀·채널을 가리키는지 확인합니다.',
    where: '⚙️ 관리 › 알림·자동화',
    go: { tab: 'auto' },
    cautions: ['예약 알림 흐름은 만든 사람 계정으로 돕니다. 만든 관리자가 떠나면 공동 소유자를 넣고 연결도 새 관리자 계정으로 바꿉니다(‘앱 소유권·계정 넘기기’ 항목).', '흐름을 다시 만들거나 넘겨받으면 설정을 맞춥니다: \'SharePoint 항목 가져오기\' 상위 개수 500, \'각각에 적용\' 동시성 제어 켜기·병렬 3, 맨 위 반복(트리거) 동시성은 1 그대로(두 번 보내지지 않게).']
  },
  {
    id: 'dutyPlan',
    group: 'calendar',
    title: '지도 당번표 새로 정하기',
    what: '지도 당번 담당자가 새 학년도 3월 당번을 정하고 안내를 보냅니다(관리자는 담당자가 정했는지만 확인).',
    cautions: ['개교기념일 같은 학교만 쉬는 날은 당번 정하기에서 ‘없음’으로 고릅니다.'],
    where: '지도 당번 › 당번 정하기',
    feature: 'duty',
    featureTab: 'plan'
  },

  // ------------------------------------------------------------ 마무리
  {
    id: 'features',
    group: 'finish',
    title: '기능 켜기·끄기 점검',
    what: '새 학년도에 쓸 기능이 켜져 있는지, 누구에게 보이는지 확인합니다. 회람 확인(선생님께 채팅 보내기 안)·설문 결과 모으기(보고서 올리기 안)처럼 다른 기능 안의 탭은 표 아래 \'다른 기능 안의 탭\'에서 정합니다.',
    where: '⚙️ 관리 › 기능 켜기·끄기',
    go: { tab: 'features' }
  },
  {
    id: 'notice',
    group: 'finish',
    title: '처음 화면 공지',
    what: '처음 화면 공지에 새 학년도 안내(새로 오신 선생님용 사용법 등)를 올립니다.',
    where: '⚙️ 관리 › 처음 화면 공지',
    go: { tab: 'home' },
    optional: true
  },
  {
    id: 'rooms',
    group: 'finish',
    title: '특별실 설정 확인',
    what: '특별실 이름·설명·하루 교시 수가 새 학년도와 맞는지 확인합니다(교실 배치가 바뀐 경우).',
    where: '특별실 예약 › ⚙️ 특별실 설정',
    feature: 'rooms',
    featureTab: 'setup',
    optional: true
  },
  {
    id: 'teamsApps',
    group: 'finish',
    title: 'Teams 앱 배포·왼쪽 고정 확인(편의 기능·선생님께 채팅)',
    what: '새로 오신 선생님 Teams 왼쪽에 「대진고 편의 기능」과 「선생님께 채팅」 앱이 보이는지 확인합니다. 두 앱은 같은 사용 대상(교사 그룹 등)에 설치하고 설정 정책(전역)의 고정된 앱에 넣어 두었으므로, 그 대상에 들어간 새 계정은 저절로 생깁니다. 안 보이면 앱의 사용 대상·설치와 고정된 앱을 확인합니다.',
    where: 'Teams 관리 센터 › Teams 앱 › 앱 관리 › 앱 이름 › 사용자 및 그룹(사용 대상·설치) / 설정 정책 › 전역 › 고정된 앱',
    when: '3월 첫 주(새 선생님 계정을 만든 뒤)',
    perms: 'Teams 관리자 또는 전역 관리자.',
    cautions: [
      '사용 대상·설치는 두 앱을 똑같이 맞춥니다. 가능하면 교사(교직원) 그룹으로 둡니다. 모든 사용자로 두면 학생 계정 Teams에도 보이고 고정됩니다.',
      '앱 중심 관리로 바뀐 학교는 설정 정책의 ‘설치된 앱’을 고칠 수 없습니다. 설치는 앱 관리 › 앱 › 사용자 및 그룹 › 설치에서, 고정만 설정 정책에서 합니다.',
      '「선생님께 채팅」은 편의 기능 앱의 ‘선생님께 채팅 보내기’ 화면만 여는 별도 앱입니다(같은 웹 주소에 ?app=chat). 운영 배포를 하면 두 앱이 함께 바뀌므로 앱 zip을 다시 올릴 필요는 없습니다. 운영을 1.85.0보다 옛 버전으로 되돌리면 이 앱이 편의 기능 전체를 보이니 되돌린 동안 고정을 빼 둡니다.',
      '앱 zip은 저장소 teams/chat-app/(운영)·teams/chat-test-app/(테스트)의 manifest.json·color.png·outline.png 세 파일만 폴더 없이 묶습니다. 이름·아이콘을 바꿀 때만 manifest의 version을 올려 앱 관리 › 앱 › 파일 업로드로 바꿉니다.',
      '설치·고정을 바꾸면 선생님 Teams에 반영되기까지 보통 몇 시간~하루, 드물게 며칠 걸립니다.'
    ]
  },
  {
    id: 'smoke',
    group: 'finish',
    title: '선생님 한 분과 실제로 확인',
    what: '담임 한 분과 비담임 한 분에게 앱을 열어 보게 하고, 우리 반(보고서 탭 포함)·시간표가 새 반으로 나오는지 확인합니다.',
    where: '처음 화면',
    cautions: ['보고서 폴더(학년도·반 폴더)는 3월 첫 보고서를 올릴 때 저절로 생깁니다. 따로 만들 필요가 없습니다.']
  }
];

// ---------------------------------------------------------------- 기록

export type StepState = 'done' | 'skip';

export interface IStepRecord {
  state: StepState;
  by: string;
  email: string;
  at: string;
  note?: string;
}

export interface IChecklistFile {
  v: 1;
  years: { [year: string]: { [id: string]: IStepRecord } };
}

export const CHECKLIST_FILE = '새 학년도 체크리스트.json';
/** 깨진 기록 파일을 덮어쓰기 전에 남기는 사본 */
export const CHECKLIST_BROKEN = '새 학년도 체크리스트(깨진 파일 보관).json';

/** 기록 열쇠로 쓸 수 있는 id(‘__proto__’·‘constructor’ 같은 것 막음) */
export function validId(id: string): boolean {
  return /^[A-Za-z][A-Za-z0-9_-]{0,40}$/.test(id) && id !== 'constructor' && id !== 'prototype';
}

/** 역할(담당자) '이 담당자로 확인' 기록 id. 설정 키의 점·특수 문자는 _로 */
export function roleCheckId(roleKey: string): string {
  return ('r_' + roleKey.replace(/[^A-Za-z0-9_-]/g, '_')).slice(0, 41);
}
export const NOTE_MAX = 300;

function str(v: unknown, max: number): string {
  return typeof v === 'string' ? v.slice(0, max) : '';
}

/** 손으로 고쳤거나 깨진 파일도 멈추지 않게: 모양이 맞는 기록만 남긴다 */
export function cleanChecklist(raw: unknown): IChecklistFile {
  const out: IChecklistFile = { v: 1, years: {} };
  if (!raw || typeof raw !== 'object') return out;
  const years = (raw as { years?: unknown }).years;
  if (!years || typeof years !== 'object' || Array.isArray(years)) return out;
  for (const y of Object.keys(years as object)) {
    if (!/^\d{4}$/.test(y)) continue;
    const recs = (years as { [k: string]: unknown })[y];
    if (!recs || typeof recs !== 'object' || Array.isArray(recs)) continue;
    const clean: { [id: string]: IStepRecord } = {};
    for (const id of Object.keys(recs as object)) {
      // 손으로 고친 파일의 '__proto__' 같은 열쇠로 객체 모양이 바뀌지 않게
      if (!validId(id)) continue;
      const r = (recs as { [k: string]: unknown })[id] as Partial<IStepRecord> | null;
      if (!r || typeof r !== 'object') continue;
      if (r.state !== 'done' && r.state !== 'skip') continue;
      const at = str(r.at, 40);
      if (!at || isNaN(Date.parse(at))) continue;
      const rec: IStepRecord = { state: r.state, by: str(r.by, 60) || '(이름 없음)', email: str(r.email, 120), at };
      const note = str(r.note, NOTE_MAX).trim();
      if (note) rec.note = note;
      clean[id] = rec;
    }
    out.years[y] = clean;
  }
  return out;
}

/**
 * 한 항목만 바꾼 새 파일(다른 항목·다른 학년도는 최신 파일 그대로). rec가 없으면 그 항목 기록을 지운다.
 * 두 관리자가 동시에 다른 항목을 체크해도 서로 지우지 않게, 저장 직전에 다시 읽은 latest에 얹는다.
 */
export function withRecord(latest: IChecklistFile, year: number, id: string, rec: IStepRecord | undefined): IChecklistFile {
  const y = String(year);
  if (!/^\d{4}$/.test(y) || !validId(id)) throw new Error('잘못된 체크리스트 항목입니다.');
  const cur = { ...(latest.years[y] || {}) };
  if (rec) cur[id] = rec;
  else delete cur[id];
  return { v: 1, years: { ...latest.years, [y]: cur } };
}

export function yearRecords(file: IChecklistFile, year: number): { [id: string]: IStepRecord } {
  return file.years[String(year)] || {};
}

/** 지금 목록에 있는 항목만 센 진행 */
export function progress(recs: { [id: string]: IStepRecord }, steps: IYearStep[] = YEAR_STEPS): { done: number; skip: number; total: number } {
  let done = 0;
  let skip = 0;
  for (const s of steps) {
    const r = recs[s.id];
    if (r && r.state === 'done') done++;
    else if (r && r.state === 'skip') skip++;
  }
  return { done, skip, total: steps.length };
}

/** 바로 가기가 지금 열리는가: part가 있으면 그 갈래가 화면에 있어야 한다 */
export function goReady(step: IYearStep, tabs: string[], parts: string[]): boolean {
  if (!step.go) return false;
  if (tabs.indexOf(step.go.tab) < 0) return false;
  if (step.go.part && step.go.tab === 'newYear' && parts.indexOf(step.go.part) < 0) return false;
  return true;
}

/** 이 학년도 준비가 시작된 날(지난해 11월 1일). 담당자 '이번 준비 기간에 바꿈' 판단에 쓴다 */
export function prepStart(year: number): Date {
  return new Date(year - 1, 10, 1);
}

export function changedThisPrep(at: string | undefined, year: number): boolean {
  if (!at) return false;
  const t = Date.parse(at);
  return !isNaN(t) && t >= prepStart(year).getTime();
}

/** 체크리스트 기본 학년도: 10~12월은 다음 해, 1~9월은 올해(1·2월은 곧 시작할 학년도) */
export function defaultChecklistYear(d: Date = new Date()): number {
  const m = d.getMonth();
  if (m >= 9) return d.getFullYear() + 1;
  return d.getFullYear();
}

/**
 * 평소 권한(REQUIRED_SCOPES) 말고, 기능을 쓸 때 동의 창이 뜨는 위임 권한(인수인계 문서 4장).
 * 코드에 새 권한을 쓰면 여기나 항목 perms에 넣는다(yearChecklist.test.ts가 코드에서 찾아 확인).
 */
export const EXTRA_SCOPES: { scope: string; why: string }[] = [
  { scope: 'Chat.Read', why: '채팅 보내기의 1:1 대화 읽기' },
  { scope: 'Chat.ReadWrite', why: '1:1 대화의 내 메시지 삭제, Teams 안 읽음 숫자 지우기' },
  { scope: 'Calendars.ReadWrite', why: '📅 모임 예약(모임 만들기·바쁜 시간 보기)' },
  { scope: 'Calendars.ReadWrite.Shared', why: '학교 학사력 바로 읽기(모든 선생님)·학사력 일정 넣기(관리자). 관리자 동의를 한 번 받으면 선생님은 따로 할 일 없음' },
  { scope: 'Sites.Manage.All', why: '예약 알림 목록 처음 만들기(관리자, 한 번)' },
  { scope: 'User.ReadWrite.All', why: '선생님·학생 M365 계정 정보 바꾸기, M365 간편 관리센터(관리자·담당자)' },
  { scope: 'GroupMember.ReadWrite.All', why: '학생 반 그룹 옮기기, 선생님 그룹 넣기·빼기, 관리센터 그룹 넣기·빼기(관리자·담당자)' },
  { scope: 'Group.ReadWrite.All', why: '관리센터 그룹 만들기·되돌리기(관리자·담당자)' },
  { scope: 'LicenseAssignment.ReadWrite.All', why: '신입생·선생님 라이선스 주기·빼기, 라이선스 이름 읽기, 관리센터 라이선스 주기·회수(관리자·담당자)' },
  { scope: 'RoleManagement.Read.Directory', why: '관리센터: 관리자 역할이 있는 계정 알아보기(보호용, 읽기만)' },
  { scope: 'AdministrativeUnit.ReadWrite.All', why: '담임 비밀번호 권한 맞추기 — 반별 관리 단위(관리자)' },
  { scope: 'RoleManagement.ReadWrite.Directory', why: '담임 비밀번호 권한 맞추기 — 담임에게 반 범위 역할 주기(관리자), 메일 그룹 자동 실행기 만들기 — 관리 ID에 Exchange 관리자 역할 주기(전역 관리자, 한 번)' },
  { scope: 'AppRoleAssignment.ReadWrite.All', why: '메일 그룹 자동 실행기 만들기 — 관리 ID에 Exchange.ManageAsApp 권한 주기(전역 관리자, 한 번)' },
  { scope: 'Application.Read.All', why: '메일 그룹 자동 실행기 만들기 — Exchange Online 앱 찾기(전역 관리자, 한 번)' },
  { scope: 'Azure Service Management user_impersonation', why: '메일 그룹 자동 실행기 만들기·실행(Azure 역할 범위 안에서만: 구독 소유자, 실행기의 Automation Operator)' },
  { scope: 'User-PasswordProfile.ReadWrite.All', why: '우리 반 › 계정 비밀번호(담임), 학생 계정 대표 비밀번호 초기화(관리자), M365 간편 관리센터 비밀번호 초기화' },
  { scope: 'AllSites.FullControl', why: 'SharePoint 파일 권한 바꾸기(시험 감독 채널 파일 보기 권한, 관리센터 기록 폴더를 관리자·담당자만 편집 등, SharePoint 위임 권한·관리자 동의)' },
  { scope: 'Sites.Read.All', why: '✨ Copilot 단추(Copilot 라이선스 있는 선생님, 아래 6개·Chat.Read와 함께)' },
  { scope: 'Mail.Read', why: '✨ Copilot 단추' },
  { scope: 'People.Read.All', why: '✨ Copilot 단추' },
  { scope: 'OnlineMeetingTranscript.Read.All', why: '✨ Copilot 단추' },
  { scope: 'ChannelMessage.Read.All', why: '✨ Copilot 단추' },
  { scope: 'ExternalItem.Read.All', why: '✨ Copilot 단추' }
];

/**
 * 기록 파일 글자 → 기록. 비었거나 없으면 빈 기록, JSON이 깨졌으면 broken = true(빈 기록으로 보고,
 * 저장하기 전에 원본을 CHECKLIST_BROKEN으로 남긴다).
 */
export function parseChecklistText(text: string | undefined): { file: IChecklistFile; broken: boolean } {
  const t = (text || '').replace(/^﻿/, '').trim();
  if (!t) return { file: { v: 1, years: {} }, broken: false };
  try {
    return { file: cleanChecklist(JSON.parse(t)), broken: false };
  } catch {
    return { file: { v: 1, years: {} }, broken: true };
  }
}

/** 화면에서 본 기록과 지금 파일의 기록이 같은가(다른 관리자가 그사이 바꿨는지) */
export function sameRecord(a: IStepRecord | undefined, b: IStepRecord | undefined): boolean {
  if (!a || !b) return !a && !b;
  return a.state === b.state && a.at === b.at && a.email === b.email && (a.note || '') === (b.note || '');
}
