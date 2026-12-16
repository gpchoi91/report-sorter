/**
 * 기능 안 💡 안내 상자의 글. 관리자가 ⚙️ 관리 › 설명 고치기에서 바꾸면 settings.texts.guides에 저장되고, 여기 글은 기본값이 된다.
 * 글 속 **글자**는 굵게 보인다.
 */
import { HELPER_AGENT_NOTE } from './helperAgent';

/** all = 모두, managers = 관리자·담당자만, managerOnly = 담당자만, admin = 관리자만(예전 값) */
export type GuideWho = 'all' | 'managers' | 'managerOnly' | 'admin';

export interface IGuideLine {
  text: string;
  /** 누구에게 보일지(없으면 모두) */
  who?: GuideWho;
  /** 처음 화면 안내: 이 기능 타일이 보일 때만 */
  feature?: string;
}

export interface IGuideText {
  title?: string;
  intro?: string;
  lines?: IGuideLine[];
  foot?: string;
}

export interface IGuideDef extends IGuideText {
  id: string;
  /** 설명 고치기에서 묶어 보여 줄 기능(home = 처음 화면) */
  feature: string;
  title: string;
  lines: IGuideLine[];
  ordered?: boolean;
}

export interface ITileText {
  who?: string;
  desc?: string;
}

/** 기능 안 탭: 순서(탭 key)와 바꾼 이름 */
export interface ITabText {
  order?: string[];
  names?: { [key: string]: string };
}

export interface ITexts {
  tiles?: { [feature: string]: ITileText };
  guides?: { [id: string]: IGuideText };
  tabs?: { [feature: string]: ITabText };
  /** 기능 화면 맨 위 소개 글 */
  intros?: { [feature: string]: string };
  /** 기능 이름(처음 화면 타일·기능 화면 제목). 기본과 다른 것만 */
  names?: { [feature: string]: string };
}

/** 기능 화면 맨 위 소개 글 기본값(없으면 비어 있음) */
export const FEATURE_INTROS: { [feature: string]: string } = {
  circular: '공문·안내를 회람으로 돌리고, 누가 읽고 확인했는지 봅니다.',
  m365: '학교 Microsoft 365 계정을 골라 한 번에 바꾸고, 계정·그룹을 만듭니다. 미리 보기 → 확인 → 실행 순서이고 바꾸기 전 값은 기록에 남습니다.'
};

const L = (text: string, who?: GuideWho, feature?: string): IGuideLine => ({ text, ...(who && who !== 'all' ? { who } : {}), ...(feature ? { feature } : {}) });

export const GUIDES: IGuideDef[] = [
  {
    id: 'home',
    feature: 'home',
    title: '처음 쓰시나요?',
    intro: '대진고 편의 기능은 선생님 업무를 돕는 기능을 모아 둔 앱입니다.',
    lines: [
      L('여러 선생님께 같은 내용을 한 분씩 1:1 채팅으로 보내려면 **선생님께 채팅 보내기**를 고르세요. **1:1 대화** 탭에서는 한 선생님과 주고받은 대화를 보고 바로 답할 수 있고, 모임 예약·투표도 보낼 수 있습니다.', 'all', 'chat'),
      L('보강·수업변경 엑셀이나 시험 감독배정표로 해당 선생님께 알리려면 **수업 변경·시험 감독 안내**를 고르세요.', 'all', 'classChange'),
      L('활동을 진행하고 학생 보고서를 걷은 선생님은 **보고서 올리기**를 고르세요.', 'all', 'upload'),
      L('우리 반 학생이 낸 보고서는 담임 선생님이 **우리 반**의 **보고서** 탭에서 보고 zip으로 내려받습니다.', 'all', 'homeroom'),
      L('선생님이나 반의 주간 시간표를 보려면 **시간표 확인**을 고르세요.', 'all', 'schedule'),
      L('전입·전출·자퇴 학생을 확인하려면 **학적변동**을 고르세요.', 'all', 'enrollment'),
      L('학생 시간표, 반별 수업, 이동반 명단을 찾으려면 **수업·분반 조회**를 고르세요.', 'all', 'lookup'),
      L('경건반·중식지도·정문지도 당번을 보거나 바꾸려면 **지도 당번**을 고르세요.', 'all', 'duty'),
      L('우리 반 시간표·학생 정보·수업 선생님을 보고 출결·학적 알림을 보내려면 **우리 반**을 고르세요(담임 선생님).', 'all', 'myclass'),
      L('공문·안내를 돌리고 누가 확인했는지 보려면 **선생님께 채팅 보내기**의 **회람 확인** 탭을 여세요.', 'all', 'circular'),
      L('과학실·컴퓨터실 같은 특별실을 쓰려면 **특별실 예약**을 고르세요.', 'all', 'rooms'),
      L('Forms 설문 응답을 반별로 나눠 담임 선생님께 보내려면 **보고서 올리기**의 **설문 결과 모으기** 탭을 여세요.', 'all', 'survey'),
      L('부서에서 안내한 연수의 연수증을 내거나, 부서 연수 담당자로 제출 현황을 보려면 **연수증 제출**을 고르세요.', 'all', 'training'),
      L('학교 Microsoft 365 계정의 그룹·라이선스·비밀번호를 바꾸거나 계정·그룹을 만들려면 **M365 간편 관리센터**를 고르세요(관리자·담당자).', 'all', 'm365'),
      L('부서 이름 타일(예: **교무부**)은 그 부서 선생님께만 보이는 **부서 공간**입니다. 부서 공지와 업무 분장을 보고, 내 업무를 확인했다고 표시합니다.', 'all', 'dept'),
      L('수업 변경·학적변동·지도 당번·부서 연수 담당은 관리자가 지정합니다. 담당자가 다음 분께 넘기면 인수인계 요청으로 남고 관리자가 반영합니다. 맡으셨으면 관리자에게 말씀해 주세요. 지정되면 그 기능이 보입니다.'),
      L(
        '담당자·기능 켜기·끄기·선생님 명단·설명 같은 설정은 맨 끝 **⚙️ 관리**에서 바꿉니다(관리자에게만 보입니다). 점검 중·숨김으로 둔 기능은 회색 타일의 **관리자로 열기**나 ⚙️ 관리 › 기능 켜기·끄기의 **열기**로 들어갑니다.',
        'admin'
      ),
      L('타일이 크면 타일 위 **☰ 이름만**을 누르세요(**▦ 설명까지**로 다시 크게). 자주 쓰는 기능은 **↕ 순서 바꾸기**를 누른 뒤 타일을 끌어서 앞으로 옮깁니다. 둘 다 나에게만 적용됩니다.'),
      L('맨 위 **오늘 한눈에**에는 오늘 내 수업과 바뀐 수업(지도 당번을 쓰면 내 당번도)이 보입니다. 주말에는 월요일을 미리 보여 주고, 필요 없으면 **접기**를 누르세요.'),
      L("같은 이름 선생님은 시간표·명단에 '김영수(국어)'처럼 괄호로 과목을 적어 주세요."),
      L('회색 **점검 중** 타일은 관리자가 잠시 멈춘 기능입니다.'),
      L('파일을 내려받을 때 화면 위에 ‘내려받기가 시작되지 않으면…’ 안내가 한 번 뜰 수 있습니다(앱을 열 때마다 한 번만). 정말 받아지지 않으면 Teams 데스크톱 앱이 막은 것이니, 이 앱을 브라우저에서 웹 Teams나 앱 웹 주소(내려받기 안내 상자에 나오는 주소, **주소 복사**로 복사)로 열어 다시 받으세요(SharePoint 페이지의 예전 웹 파트는 쓰지 않음).'),
      L('Teams 앱·앱 웹 주소에서 채널에 올리는 단추(예: 주간 계획의 **채널에 올리기**)를 처음 누르면 Microsoft 권한 확인 창(영어일 수 있음)이 뜰 수 있습니다. **동의**(Accept)를 누르세요. 두 번 거절하거나 창을 닫으면 앱을 닫았다 다시 열기 전까지 창이 다시 뜨지 않으니, 앱을 다시 연 뒤 같은 단추를 누르세요. 창에 **관리자 승인 필요**가 보이면 화면의 안내를 관리자에게 보내 주세요.'),
      L('기능 화면에 **이 화면에서 예상하지 못한 문제가 생겼습니다**가 뜨면 **🔄 다시 열기**를 눌러 보세요. 계속되면 📮 오류·개선 요청으로 알려 주시고, 접힌 **관리자용 자세히**를 펼쳐 그 안의 글도 함께 붙여 주세요.'),
      L(HELPER_AGENT_NOTE),
      L('기능 안에서는 오른쪽 위 **← 처음 화면**이나 왼쪽 위 학교 이름을 누르면 이 화면으로 돌아옵니다.')
    ]
  },
  {
    id: 'chat',
    feature: 'chat',
    title: '이렇게 쓰세요',
    lines: [
      L('왼쪽에서 받는 선생님을 고르세요. 담임·부장 묶음이나 부서 이름 옆 체크박스로 한꺼번에 고를 수 있습니다.'),
      L('찾기 칸 아래 **부서별 / 교과별 / 저장한 묶음**을 바꿀 수 있습니다. 교과별은 교과 › 세부 교과 › 선생님 순서로 펼쳐지고, 체크박스로 한꺼번에 고릅니다. 자주 보내는 분들은 **📌 묶음으로 저장**해 두면 저장한 묶음 탭에 나옵니다.'),
      L('교과 묶음은 처음엔 교사 시간표의 과목으로 자동으로 만들어집니다. 관리자는 **⚙️ 관리 › 교과·부서 묶음**에서 교과 묶음과 부서 묶음을 직접 고칠 수 있습니다.', 'admin'),
      L('오른쪽에 메시지를 쓰고 필요하면 파일을 붙입니다. **{이름}**을 넣으면 받는 선생님 이름으로 바뀝니다(예: {이름} 선생님 → 홍길동 선생님).'),
      L('입력 칸 아래 **가**를 누르면 굵게·목록·인용·링크 같은 서식을, **😊**로 이모지를, **❕**로 중요·긴급 표시를 넣을 수 있습니다.'),
      L('캡처한 그림을 입력 칸에 붙여 넣으면(Ctrl+V) Teams처럼 작은 그림으로 들어가고, 받는 선생님은 눌러서 크게 볼 수 있습니다.'),
      L('**📅**를 누르면 고른 선생님들과 Teams 모임을 예약하고(Outlook 초대가 감), **📊**를 누르면 투표를 만들어 보냅니다. 입력 칸에 써 둔 메시지(·파일)는 **함께 보내기**를 켜 두면 모임 안내·투표 바로 앞에 같이 갑니다. 투표 결과는 **투표** 탭에서 봅니다.'),
      L('보내기를 누르면 선생님마다 따로 1:1 채팅이 갑니다. 단체방은 생기지 않고 답장도 각자 1:1로 옵니다.'),
      L("파일은 선생님 OneDrive의 'Microsoft Teams 채팅 파일' 폴더에 올라가고, 받는 선생님만 열 수 있게 공유됩니다."),
      L('공문·안내를 돌리고 누가 확인했는지 보려면 위 **회람 확인** 탭을 여세요.', 'all', 'circular')
    ]
  },
  {
    id: 'chatDirect',
    feature: 'chat',
    title: '1:1 대화는 이렇게 씁니다',
    lines: [
      L('왼쪽에서 선생님을 고르면 Teams에서 그 선생님과 주고받은 1:1 대화가 보이고, 아래 칸에서 바로 답하거나 파일을 붙여 보낼 수 있습니다.'),
      L('다른 선생님을 고르면 그 선생님과의 대화로 바뀝니다. 새 메시지는 15초마다 확인합니다. 최근 대화의 빨간 점은 Teams에서 아직 읽지 않은 대화입니다. 이 앱에서 대화를 열어 새 메시지를 보면 Teams의 안 읽음 숫자도 지워질 수 있습니다(학교 설정에 따라 다름).'),
      L('입력 칸 아래 **가**(서식), **😊**(이모지), **❕**(중요·긴급 표시), **📎**(파일), **📅**(모임 예약), **📊**(투표)를 쓸 수 있습니다. 목록 안에서 Enter는 다음 줄입니다.'),
      L('캡처한 그림은 입력 칸에 붙여 넣으면(Ctrl+V) 작은 그림으로 들어갑니다. ✕로 뺄 수 있습니다.'),
      L('**📅 모임 예약**에서는 그날 두 분의 수업과 Outlook 바쁜 시간을 보며 시간을 고릅니다. 모임은 내 Outlook 일정에 생기고 상대 선생님께 초대가 갑니다. 입력 칸에 써 둔 메시지는 **함께 보내기**를 켜 두면 모임 안내 바로 앞에 같이 갑니다.'),
      L('메시지 위에 마우스를 올리면(휴대폰은 메시지를 누르면) 👍❤️😆😮😢😡 반응과 **⋯** 메뉴가 보입니다. ⋯에서 **따옴표로 회신**·**전달**(다른 선생님께)·**링크 복사**·**이 메시지 저장**·**삭제**(내 메시지만)를 합니다.'),
      L('저장한 메시지는 왼쪽 위 **🔖 저장한 메시지**에 모입니다. 내 OneDrive의 ‘앱 자료 › 대진고 편의 기능’ 폴더에 저장되어 나만 보고, SharePoint 페이지·Teams·웹 어디서 열어도 같은 목록입니다(Teams의 저장 목록과는 따로). 누르면 그 대화로 가서 메시지를 표시합니다.'),
      L('OneDrive를 아직 한 번도 열지 않았으면 저장한 메시지가 이 창에서만 보입니다. office.com에서 OneDrive를 처음 한 번 열어 주세요.'),
      L('앱의 예전 버전은 저장한 메시지를 공용 설정 폴더의 **사용자 설정/{계정}.json**에 두었습니다. 앱을 열면 본인 OneDrive로 옮기고 그 파일의 지난 버전도 지웁니다. 선생님이 지난 버전을 지우지 못하면(학교 설정에 따라 그 선생님의 1:1 대화 저장 메시지 아래에 ‘…관리자에게 ⚙️ 관리 › 파일·연결의 선생님 설정 파일 지난 버전 지우기를 부탁해 주세요’ 안내가 뜨고, 선생님이 그 일을 부탁해 옴) 관리자가 정리합니다: 먼저 **⚙️ 관리 › 파일·연결**의 앱 설정 폴더 줄에서 **선생님 설정 파일 지난 버전 지우기**를 한 번 누르면 모든 선생님 파일의 지난 버전을 한꺼번에 지웁니다(끝나면 사이트 **휴지통**(1단계·2단계)에서 이름 뒤에 버전 번호가 붙은 항목도 지움). 그래도 지우지 못한 파일만 SharePoint에서 ‘00. 앱 설정 › 사용자 설정’ 폴더의 파일을 골라 ⋯ › **버전 기록** › **모든 버전 삭제**(지금 버전은 남음)를 파일마다 누른 뒤, 사이트 **휴지통**(1단계·2단계)에서 그 지운 버전들만 골라 지웁니다. 파일이 많으면 PnP PowerShell의 **Remove-PnPFileVersion -All**로 한 번에 지울 수 있습니다.', 'admin'),
      L('메시지 삭제에는 Microsoft Graph 위임 권한 Chat.ReadWrite가 필요합니다. 처음 쓸 때 동의 창이 뜰 수 있습니다.', 'admin'),
      L('대화가 길면 대화 칸 오른쪽 스크롤 막대로 위아래를 오갑니다. 대화 칸은 화면 높이에 맞춰집니다.'),
      L('보낸 메시지는 Teams 채팅에 그대로 남습니다(Teams에서 보낸 것과 같음).')
    ]
  },
  {
    id: 'chatPoll',
    feature: 'chat',
    title: '투표는 이렇게 씁니다',
    lines: [
      L('새 투표는 **여러 선생님께 보내기**나 **1:1 대화**의 입력 칸 아래 **📊** 단추로 만듭니다. 받는 선생님께는 채팅으로 투표 카드가 갑니다. 입력 칸에 써 둔 메시지(·파일)는 **함께 보내기**를 켜 두면 투표 바로 앞에 같이 갑니다.'),
      L('카드의 **투표하기**를 누르면 이 화면이 열립니다. 항목을 고르고 **투표하기**를 누르세요. 마감 전에는 **바꾸기**로 다시 고를 수 있습니다.'),
      L('**받은 투표**의 빨간 점은 아직 투표하지 않은 것입니다. **내가 만든 투표**에서 결과·아직 안 한 분을 보고, 다시 알리기·마감·결과 내려받기·지우기를 합니다.'),
      L('익명 투표는 앱 화면·내려받은 결과에서 누가 무엇을 골랐는지 보이지 않습니다. 결과를 투표한 분께도 보일지는 만들 때 정합니다.'),
      L('다만 익명 투표도 고른 표는 계정과 함께 앱 설정 폴더의 투표 파일에 저장됩니다. 그 폴더를 열 수 있는 관리자는 파일을 열어 누가 무엇을 골랐는지 볼 수 있으니, 완전한 비밀 투표가 필요하면 Microsoft Forms의 익명 설문을 쓰세요.'),
      L('관리자는 **⚙️ 관리 › 모든 투표**에서 다른 선생님이 만든 투표도 보고 마감하거나 지울 수 있습니다.', 'admin')
    ]
  },
  {
    id: 'classChange',
    feature: 'classChange',
    title: '이렇게 쓰세요',
    lines: [
      L('수업 변경 엑셀(**보강수업 현황** 또는 **수업변경 시간표**)을 올리면, 시간표가 바뀌는 선생님과 그 반 담임 선생님을 찾아 안내문을 만듭니다.'),
      L('수업변경 시간표는 학기 시간표와 비교해 달라진 칸만 골라 냅니다.'),
      L('날짜가 잘못 읽혔으면(예: 12.1 → 12월 10일) 날짜 칸에서 바로 고치세요.'),
      L('받지 않을 선생님은 체크를 끄고, 머리말·맺음말을 고친 뒤 보내기를 누르면 선생님마다 1:1 채팅이 갑니다.'),
      L('**당일 알림**을 켜 두면 변경 당일 아침 7시 30분에 Workflows(Power Automate)가 변경된 선생님과 담임 선생님께 한 번 더 알려 드립니다(원래 선생님은 제외).'),
      L('잘못 보냈거나 시험으로 보낸 안내는 **📬 예약된 당일 알림**에서 지우면 아침에 가지 않습니다.', 'managers')
    ]
  },
  {
    id: 'upload1',
    feature: 'upload',
    title: '① 활동 정보: 어떤 활동의 보고서인지 적어 주세요',
    lines: [
      L('**학년도**는 보통 그대로 두면 됩니다(3월부터 새 학년도).'),
      L("**활동명**은 담임 선생님이 보는 폴더 이름이 됩니다. 예: '과학 탐구 보고서', '1학기 독서 감상문'."),
      L('다른 반에 이미 올린 활동이면 목록에서 **같은 이름을 골라** 주세요. 이름이 조금이라도 다르면 폴더가 따로 생깁니다.'),
      L('**활동 설명·생기부 영역·비고**는 적지 않아도 됩니다. 적으면 담임 선생님께 가는 알림과 참여기록 엑셀에 함께 남습니다. ✨ Copilot 버튼으로 설명 초안을 받을 수도 있습니다.'),
      L('여러 활동의 보고서를 한 번에 올리려면 아래 **+ 다른 활동 추가**를 누르세요. 활동마다 이름과 파일을 따로 넣습니다.'),
      L('Forms 설문 응답을 반별로 나눠 담임 선생님께 보내려면 위 **설문 결과 모으기** 탭을 여세요.', 'all', 'survey')
    ]
  },
  {
    id: 'upload2',
    feature: 'upload',
    title: '② 파일 선택: 활동마다 학생 보고서를 넣으세요',
    lines: [
      L('파일 이름에 **학번(10415)**, **1-4-15**, **1학년4반15번** 중 하나가 있으면 반을 자동으로 찾습니다. 학생 이름만 있어도 명단에서 찾아봅니다.'),
      L("hwp, hwpx, 엑셀, pdf는 물론 **zip 파일**과 **폴더**도 그대로 넣으면 안을 풀어 나눕니다. '1학년 4반'처럼 반 이름이 붙은 폴더도 알아봅니다."),
      L('여러 학생이 한 **엑셀**에 모여 있으면(한 줄에 한 학생, 또는 한 시트에 한 학생) 반별 엑셀로 나눠 줍니다.'),
      L('잘못 넣은 파일은 ✕로 빼고, 다 넣었으면 **분류 미리보기**를 누르세요. 아직 아무것도 저장되지 않습니다.')
    ]
  },
  {
    id: 'upload3',
    feature: 'upload',
    title: '③ 분류 확인: 반이 맞는지 보고 저장하세요',
    lines: [
      L('활동마다 카드가 반별로 나옵니다. 파일 아래 회색 글씨는 누구의 보고서로 보았는지와 그 근거입니다.'),
      L('**빨간 카드**는 반을 찾지 못한 파일입니다. 오른쪽에서 반을 고르거나 ✕로 빼세요. 고르지 않으면 저장하지 않습니다.'),
      L('여러 파일을 체크하면 위에 막대가 나타나 **한 번에 다른 반으로 옮길** 수 있습니다.'),
      L('참여했는데 보고서를 안 낸 학생은 활동 아래 **🙋 상자**에서 고르세요. 참여 명단을 붙여넣거나 반 명단에서 누르면 됩니다.'),
      L('보고서 파일이 하나도 없는 활동이면 활동명만 적고 분류 미리보기를 누르세요.'),
      L("맨 아래에서 담임 선생님께 갈 **채팅을 미리 보고**, 필요하면 함께 보낼 말을 적은 뒤 '저장하고 알림 보내기'를 누르세요.")
    ]
  },
  {
    id: 'upload4',
    feature: 'upload',
    title: '④ 완료: 저장이 끝났습니다',
    lines: [
      L('파일은 반마다 **학년반(담임) › 활동명** 폴더에 저장되었고, 반 폴더의 **참여기록 엑셀**에 학생별로 한 줄씩(활동 설명·생기부 영역·비고 포함) 적혔습니다. 미제출로 체크한 학생은 「미제출(활동 참여)」로 적혔습니다.'),
      L('올린 원본 파일은 학년도 폴더의 **00. 원본 백업**에 그대로 한 벌 더 보관했습니다.'),
      L("알림 칸이 '보냄'이면 그 반 담임 선생님께 Teams 채팅이 갔습니다. 여러 활동은 반마다 한 통으로 모아 보냅니다. 선생님 본인 반은 알림을 보내지 않습니다."),
      L("'열기'를 누르면 SharePoint 폴더를 바로 확인할 수 있습니다."),
      L("같은 활동의 파일이 더 있으면 '같은 활동으로 더 올리기'를 누르세요. 같은 파일을 다시 올리면 새로 만들지 않고, 이름만 같은 다른 파일은 덮어쓰지 않고 이름 뒤에 학번이나 숫자(예: 보고서 1)를 붙여 따로 보관합니다.")
    ]
  },
  {
    id: 'homeroom',
    feature: 'homeroom',
    title: '우리 반 보고서 보는 법',
    lines: [
      L('다른 선생님이 우리 반 학생 보고서를 올리면 Teams 채팅으로 알림이 오고, 여기에 활동별로 모입니다.'),
      L("**활동별 보고서**: 활동마다 **열기**로 폴더에 바로 들어가거나, **링크 복사**로 폴더 주소를 공유하거나, **zip 다운로드**로 한 번에 내려받을 수 있습니다. '전체 zip 다운로드'는 모든 활동을 한 파일로 받습니다."),
      L('**학생별 제출 현황**: 학생마다 어떤 활동을 냈는지 ✔로 보여 줍니다. 보고서를 하나 고르면 그 보고서를 **낸 학생**과 **안 낸 학생**만 따로 볼 수 있습니다.'),
      L('주황색 **🙋 미제출**은 활동은 했지만 보고서를 안 냈다고 담당 선생님이 표시한 학생입니다. 나중에 내면 ✔로 바뀌고, 잘못 표시됐으면 칸을 눌러 취소합니다.'),
      L('보고서 없이 미제출만 있는 활동은 활동별 보고서(폴더)에는 없고 이 표에만 나옵니다.'),
      L('**참여기록 엑셀**에는 학생·활동·제출 일시·담당 교사가 쌓여 있어 생활기록부 작성에 참고할 수 있습니다.')
    ]
  },
  {
    id: 'lookup',
    feature: 'lookup',
    title: '이렇게 쓰세요',
    lines: [
      L('**학생 찾기**: 학번(20103), 학년-반-번호(2-1-3), 이름 중 하나를 넣으면 그 학생의 블록별 수업과 선생님이 나옵니다.'),
      L('**반별 조회**: 학년과 반을 고르면 그 반 학생들이 듣는 수업 전체와, 학생마다 블록별로 무엇을 듣는지 한 표로 볼 수 있습니다.'),
      L('**분반 명단**: 수업을 고르면 수강 학생 명단이 나오고, 이름이나 계정을 한 번에 복사할 수 있습니다. **내 수업만**을 누르면 선생님 수업만 보입니다.'),
      L('분반 명단의 **팀즈 단체 채팅 열기**·**팀에 구성원 넣기**는 내 수업 분반에서만 보입니다. **팀즈 단체 채팅 열기**는 수강 학생(MS 계정)을 넣은 새 팀즈 단체 채팅을 엽니다(메시지를 보내기 전까지는 만들어지지 않음, 학생이 많으면 나눠 엶). **팀에 구성원 넣기**는 내가 소유자인 수업 팀(팀즈 **팀 만들기**에서 **수업**으로 만든 팀)을 골라 아직 없는 학생만 구성원으로 넣습니다. 학교 전체 팀처럼 수업 팀이 아닌 팀과 관리자가 막은 팀에는 넣을 수 없습니다. 관리자가 권한을 승인하기 전에는 안내만 보이고 아무것도 넣지 않습니다. 권한 확인 창을 실수로 닫았거나 팝업 차단에 막혔으면 ‘팀에 구성원 넣기’ 창 안의 **권한 확인 다시**를 누르면 창이 한 번 더 뜹니다(두 번 닫으면 앱을 다시 열 때까지 뜨지 않음). 팀을 고른 뒤 구성원을 잠시 읽지 못하면 **다시 읽기**를 누릅니다. 관리자 승인이 필요하면 **관리자에게 보낼 글 복사**로 관리자에게 부탁할 글을 복사할 수 있습니다. 누구의 수업인지 확인하지 못하면 두 단추 대신 까닭과 할 일이 나옵니다(같은 이름 선생님이 있으면 관리자에게 수업 편성표 교사 칸에 괄호로 과목을 적어 달라고 부탁, 학교 계정 목록을 읽지 못했으면 앱을 다시 열기).'),
      L('**이동반 편성표**: 학년의 블록 × 이동반 표로 어느 반에 무슨 수업·선생님·강의실이 있는지 봅니다. 엑셀로 내려받아 인쇄할 수 있습니다.'),
      L('**분반 현황**: 수업마다 인원과 어느 반 학생이 몇 명 오는지 봅니다. 블록 평균보다 너무 적거나 많은 수업에 색이 붙습니다.'),
      L('**한눈에 보기**: 학년 전체의 블록별·과목별 요약과, 반 학생들이 블록마다 몇 개 수업으로 흩어지는지 봅니다.'),
      L('**담임 명단**: 학년별 담임 선생님과 반 학생 수를 한눈에 봅니다. 이메일을 학년 단위로 한 번에 복사할 수 있습니다.'),
      L('반별 조회와 분반 명단의 **명렬표 엑셀**을 누르면 번호·이름과 빈 체크 칸이 있는 명렬표(수행평가·제출 확인용)를 내려받습니다.'),
      L('**📥 전체 재학생 정보 엑셀 받기**를 누르면 재학생 모두의 학번·이름·담임·계정·생년월일·전화·동아리·선택 과목이 든 엑셀 한 개를 내려받습니다(전출 학생은 빠지고 전입생은 들어감).'),
      L('이름이나 수업을 누르면 해당 화면으로 바로 넘어갑니다. 자료는 선생님 통합 자료(담당 수업)와 학생 통합 자료(수강)에서 읽어 오며, 앱에서는 고칠 수 없습니다.')
    ]
  },
  {
    id: 'schedule',
    feature: 'schedule',
    title: '이렇게 쓰세요',
    lines: [
      L('**교사 시간표**: 선생님 이름을 고르면 요일·교시별 수업과 강의실이 나옵니다. 처음에는 선생님 본인 시간표가 보입니다.'),
      L('**반 시간표**: 학년과 반을 고르면 그 반의 주간 시간표가 나옵니다. 담임 선생님은 처음에 우리 반이 보입니다.'),
      L('**빈 시간 찾기**: 선생님 여러 분을 고르면 모두 수업이 없는 요일·교시를 초록색으로 보여 줍니다. 회의·협의회 시간을 잡을 때 쓰세요.'),
      L('**보강 가능한 선생님**: 요일과 교시를 고르면 그 시간에 수업이 없는 선생님을 그날 수업이 적은 순으로 보여 줍니다.'),
      L('강의실 번호(예: 209)나 선생님 이름을 누르면 그 반·선생님 시간표로 넘어갑니다. 오늘 요일은 색으로 표시됩니다.')
    ]
  },
  {
    id: 'enrollment',
    feature: 'enrollment',
    title: '이렇게 쓰세요',
    lines: [
      L('**학적변동 현황**: 전입·편입·재입학·전출·자퇴·휴학 학생을 구분, 학년, 반, 이름으로 찾아봅니다. 아래에 학년별 집계와 학급별 현재 인원이 나옵니다.'),
      L(
        '**학적변동 입력**(담당 선생님만 보임): 한 명씩 입력하면 학적변동 엑셀의 입력표에 바로 기록됩니다. 다 입력한 뒤 **채널에 알리기**를 누르면 정해 둔 Teams 채널에 날짜와 건수만 올라가고, 학생 이름은 앱에서만 보입니다.',
        'managers'
      ),
      L(
        '새 학년도가 되면 엑셀에서 지금 시트를 복사해 **2027학년도 학적변동**처럼 새 시트를 만들고(입력 줄은 비우기), 입력 탭의 **기록하는 시트**에서 새 시트로 바꾸세요. 엑셀 현황 시트도 함께 바뀝니다.',
        'managers'
      ),
      L("목록의 ✏️ 버튼으로 잘못 입력한 줄을 고치거나 지울 수 있고, 나이스 칸을 누르면 '완료' 표시가 바뀝니다.", 'managers')
    ]
  },
  {
    id: 'duty',
    feature: 'duty',
    title: '지도 당번은 이렇게 씁니다',
    lines: [
      L('**내 당번**에서 앞으로 설 날을 보고, 사정이 생기면 **변경 요청**을 보냅니다. 요청은 그 지도의 담당 선생님께만 채팅으로 가고(담당자가 없으면 채팅 없이 기록만 되고 관리자가 처리), 담당자가 수락하면 당번표가 바뀌고 거절하면 그대로입니다.'),
      L('**당번표**에서 달별 전체 당번을 봅니다. 노란 줄이 오늘, 파란 칸이 선생님 당번입니다.'),
      L(
        '담당자는 **변경 요청 처리**, **당번 정하기**(위쪽 표에서 자리·인원을 정하고, 순번대로 한 번에 채우기, 엑셀 양식을 받아 채워 올리기, 이 달 모두 지우기, 옆의 선생님별 횟수로 골고루 나눴는지 보기), **안내 보내기**(지금 보내기·며칠 전 예약 알림) 탭을 씁니다. 이 세 탭은 관리자와 담당자에게만 보이고, 담당자는 맡은 지도만 봅니다. 당번표는 지도마다 따로 엑셀 파일(**경건반 당번표.xlsx**·**중식지도 당번표.xlsx**·**정문지도 당번표.xlsx**)입니다. 관리 › 파일·연결에 링크를 넣은 파일을 쓰고(보통 앱 설정 폴더 바로 아래), 링크가 없으면 앱 설정 폴더의 같은 이름 파일을 씁니다. 맨 위 지도 칸의 📗 단추로 엽니다. 선생님 명단 시트는 선생님 그룹에서 맞춥니다.',
        'managers'
      ),
      L('**안내 보내기**의 **예약하기**를 다시 눌러도 같은 알림이 두 번 걸리지 않습니다. 오늘 갈 알림은 그대로 두고, 내일 이후 알림은 글이 바뀐 것만 새 글로 바꿔 끼웁니다. 다른 기기나 다른 담당자가 같은 때 같은 알림을 걸어도 한 통만 남습니다(없어지거나 두 번 가지 않음). 받는 선생님에서 체크를 끈 분께 예전에 걸어 둔 알림이 있으면 지울지 묻는데, 그대로 두려면 **그대로 두기**(기본)를, 지우려면 **함께 지우기**를 누릅니다.', 'managers')
    ]
  },
  {
    id: 'exam',
    feature: 'classChange',
    title: '시험 감독 알림은 이렇게 씁니다',
    ordered: true,
    lines: [
      L("감독배정표 엑셀(시트 '배정'과 감독 번호 '넘버')을 올리면, 모의고사인지 중간·기말고사인지 알아서 읽어 선생님별 감독을 정리합니다."),
      L('시험 날·시험 이름을 확인하고, 선생님을 누르면 그분께 갈 채팅을 미리 봅니다. 계정을 못 찾은 선생님은 빨갛게 표시됩니다.'),
      L('개인 채팅과 채널 게시는 기본으로 **시험 날 아침 7:30 예약**입니다. 예약 시각을 따로 고르거나, 지금 바로 보내기·보내지 않기로 바꿀 수 있습니다. 같은 날에 이미 걸어 둔 예약(보내기 전)이 있으면 **지우고 새로 걸기** 또는 **그대로 두고 새로 더 걸기**를 고릅니다. 어느 방법으로 보내든(지금 바로 보내기·지우고 새로 걸기·그대로 두고 새로 더 걸기) 다른 화면이 같은 날 옛 예약을 막 바꾸는 중(15분 안)이면 그 분·채널에는 이번에 보내거나 걸지 않고 확인 창과 결과에 이름을 알려 드립니다. 몇 분 뒤 📋 예약 확인·보낸 기록에서 그분께 새 안내가 걸렸는지(예약 중·보냄) 보고, 없으면 다시 보내 주세요. 15분이 지나도 남아 있는 줄은 **확인 필요**로 보입니다.'),
      L('감독배정표 파일은 채널 파일 › 감독배정표 폴더에 올라가고, 기본으로 **학교 구성원 누구나 보기 가능** 링크를 만들어 개인 채팅에도 📎로 붙입니다. 채널 게시는 학적변동처럼 **알림 제목(배너)**과 배경 이미지를 넣을 수 있습니다(배너는 지금 바로 올리기에서만).'),
      L('**📋 예약 확인·보낸 기록**에서 날을 고르면 걸어 둔 메시지가 예약 중·보냄·못 보냄 가운데 어디인지와 실제 보낸 시각을 봅니다. 골라서 또는 모두 취소하고, 자동 보내기가 3번 실패해 **못 보냄**인 분께는 **못 보낸 분께 다시 보내기**로 다시 예약합니다(지난 날·같은 알림이 따로 있는 줄은 빼고). 취소할 때 그사이 이미 보낸 줄은 지우지 않고 알려 드리고, 다른 화면이 바꾸는 중이라 취소하지 못한 줄(아직 갈 수 있음)은 다시 취소해 주세요. **확인 필요**는 앱이 예약을 바꾸다 멈춰 갔는지 모르는 줄이니 받는 분께 받았는지 확인해 주세요. 다른 화면이 방금(15분 안) 잡은 줄은 **다른 화면이 바꾸는 중**으로 보이니 그 화면이 끝나기를 기다리고, 15분이 지나도 남으면 **확인 필요**가 됩니다. 취소하거나 지우지 못하면 까닭을 셋으로 나눠 알려 드립니다: **그사이 바뀜**(다른 곳에서 받는 분·날짜·시각·글을 바꿨거나 다시 보내기로 다시 걸었음), **다른 화면이 바꾸는 중**(시험 감독 안내를 다른 화면이 바꿔 거는 중), **확인하지 못함**(연결·서버 문제로 지워졌는지 알 수 없음). 앞의 둘은 아직 갈 수 있으니 목록을 다시 보고 남아 있으면 다시 골라 지워 주세요. **확인 필요** 줄은 받는 분께 확인한 뒤 이 화면에서 골라 지웁니다(다른 화면의 기록에서는 고를 수 없음). **보낸 기록 모두 지우기**는 보낸 줄만 지웁니다. 예약 시각 바로 뒤 몇 분은 자동 보내기가 보내는 중일 수 있어, 예약 시각 10분 전부터 10분 뒤까지는 예약을 바꾸지 말고 기다립니다.'),
      L('감독배정표 채널은 관리자가 이 화면 위쪽 **📢 채널 정하기** 또는 ⚙️ 관리 › 알림·자동화에서 정합니다. 채널 예약 게시는 예약 알림 흐름에 채널 단계가 있어야 합니다(⚙️ 관리 › 알림·자동화).', 'admin')
    ]
  },
  {
    id: 'myclass',
    feature: 'myclass',
    title: '우리 반은 이렇게 씁니다',
    lines: [
      L('**시간표**: 우리 반 주간 시간표입니다. 선택(이동) 수업 칸을 누르면 그 시간 우리 반 학생이 어느 선생님·강의실로 가는지 보입니다.'),
      L('**학생**: 번호·이름·MS 계정·센스쿨 계정(있을 때)·생년월일·전화·동아리를 봅니다. 전화번호를 누르면 바로 걸 수 있고, 학생 전화·보호자 전화·비고는 고칠 수 있습니다. 학생마다 **상담 기록**을 남길 수 있습니다. 학적변동 엑셀의 전입·전출·전학은 명단에 저절로 반영되고, **✏️ 고치기**에서 반에서 빼기·남기기, **➕ 학생 넣기**로 직접 고칠 수도 있습니다. 이번 주 생일인 학생은 위에 따로 보입니다.'),
      L('학생 탭의 **MS 계정 복사**·**센스쿨 계정 복사**(세미콜론으로 구분)·**팀즈 단체 채팅 열기**·**팀에 구성원 넣기**는 분반 명단과 같고, 빠진 학생(전출 등)은 뺍니다. 팀에는 수업 팀에만 넣을 수 있습니다.'),
      L('**보고서**: 우리 반 학생이 낸 활동 보고서와 학생별 제출·🙋 미제출 현황입니다.'),
      L('**수강·선생님**: 우리 반에 들어오는 교과·동아리 선생님과, 학생마다 누구에게 어떤 수업을 듣는지 봅니다.'),
      L('**출결·학적 알림**: 결석·조퇴·지각·결과·전출·전학 학생을 고르면 그날 그 학생 수업에 들어가는 선생님께만 1:1 채팅으로 알립니다. 전출·전학은 그 학생 세특을 언제까지 써 달라는 부탁을 함께 보낼 수 있습니다. 보내기 전에 받는 분마다 갈 채팅을 미리 볼 수 있습니다. NEIS 출결 입력은 따로 해 주세요.'),
      L('**세특 부탁 현황**: 세특을 부탁한 학생마다 선생님별로 ✅ 작성했어요 / ⏳ 아직을 봅니다. 부탁받은 선생님은 앱 처음 화면 맨 위 ✍️ 세특 부탁 칸에서 작성했어요를 누릅니다.'),
      L('**계정 비밀번호**: 비밀번호를 잊은 학생(한 명 또는 반 전체)의 계정 비밀번호를 학교 대표 비밀번호로 바꿉니다. 학생은 다음 로그인 때 직접 새 비밀번호를 정합니다. 관리자가 담임 비밀번호 권한을 맞춰 두어야 쓸 수 있습니다.'),
      L('**채팅 보내기**: 우리 반 교과·동아리 선생님이나 우리 반 학생을 모두 또는 골라서 1:1 채팅을 보냅니다(상담 안내 등). 메시지를 적으면 받는 모습이 미리 보입니다. **💬 학생과 1:1 대화**에서는 학생 한 명과 주고받은 Teams 대화를 보고 바로 답하거나 파일을 보낼 수 있습니다.'),
    ]
  },
  {
    id: 'circular',
    feature: 'circular',
    title: '회람 확인은 이렇게 씁니다',
    lines: [
      L('**받은 회람**에서 내용을 읽고 **확인했습니다**를 누르세요. 확인하지 않은 회람에는 빨간 점이 붙습니다.'),
      L('**새 회람**에서 받는 선생님을 고르고 제목·내용·첨부 파일·확인 기한을 적어 보내면, 선생님마다 1:1 채팅으로 알림이 갑니다.'),
      L('**보낸 회람**에서 누가 확인했는지 보고, 아직 확인하지 않은 선생님께만 다시 알리거나 확인 현황을 엑셀로 내려받습니다.'),
      L("회람과 첨부 파일은 앱 설정 폴더의 '회람' 폴더에 저장됩니다.")
    ]
  },
  {
    id: 'training',
    feature: 'training',
    title: '연수증 제출은 이렇게 씁니다',
    lines: [
      L('**내 연수**에서 마감일을 보고, 연수를 들은 뒤 **📎 올리기**로 연수증(PDF나 사진)을 냅니다. 파일은 \'이름_연수 제목\'으로 부서 연수 폴더에 저장됩니다.'),
      L('마감이 지나도 담당자가 마감하기 전까지는 낼 수 있습니다(\'늦게\'로 표시). 내지 않아도 되면 담당자에게 \'해당 없음\'을 부탁해 주세요.'),
      L('**⏸ 제출 · 확인 보류**로 보이면 연수증은 잘 냈고, 담당자가 남긴 확인(또는 다시 제출 요청)을 앱이 아직 반영하지 못해 잠시 미룬 것입니다. 다시 낼 필요는 없고, 오래 그대로면 담당자에게 말씀해 주세요.'),
      L('**연수 관리**: 연수를 등록하면 폴더가 생기고 안내 채팅이 갑니다. 선생님별 현황에서 확인·다시 제출 요청·독촉·zip 받기를 합니다.', 'managers'),
      L('연수증 **확인** 표시는 관리자·그 부서 연수 담당자가 남긴 것만 인정합니다. 누가 남겼는지 확인할 수 없는 표시는 **✔? 다시 확인 필요**로 보이니, 연수증을 열어 보고 다시 **확인**을 눌러 주세요.', 'managers'),
      L('**부서·담당자**: 부서를 만들고 **👥 담당자 지정**으로 부서 연수 담당자를 정합니다(⚙️ 관리 › 담당자·권한의 **바꾸기**에서도 같습니다).', 'admin')
    ]
  },
  {
    id: 'm365',
    feature: 'm365',
    title: 'M365 간편 관리센터는 이렇게 씁니다',
    ordered: true,
    lines: [
      L('**계정 바꾸기**: 바꿀 계정을 찾아 넣거나, 그룹 회원·주소 목록으로 한꺼번에 넣습니다.'),
      L('할 일을 고르고 **미리 보기**에서 사람마다 바뀔 값을 봅니다. 이미 그런 것은 ＝(그대로), 앱이 막는 것은 ⛔(이유와 함께)로 보입니다.'),
      L('여러 명이면 **한 명 먼저 해 보기**로 확인한 뒤 모두 바꿉니다. 처음 실행할 때 권한 동의 창이 뜹니다.'),
      L('**🔄 학적변동 계정**: 위 학적변동 목록에서 학생을 고르면 아래 칸이 채워집니다. 전입은 계정을 만들고, 전출·자퇴는 로그인 막기·라이선스 회수 뒤 30일이 지나면 삭제합니다. 관리 센터에서 직접 했으면 ‘이미 처리함’을 체크하고, 대표 비밀번호는 맨 위 🔑 칸에서 바꿉니다.'),
      L('**계정 만들기**로 교직원·학생 계정을, **그룹 만들기/삭제**로 그룹을 만들거나 지우고, **기록·되돌리기**에서 되돌립니다(비밀번호·보안 그룹·메일 그룹 삭제는 되돌릴 수 없음, Microsoft 365 그룹은 30일 안 되살림).'),
      L('바꾸려면 내 계정에 Microsoft 365 관리자 역할(사용자 관리자 등)이 있어야 합니다. 관리자 역할 계정·내 계정·학교 서버 동기화 계정은 앱이 보호합니다.'),
      L('담당자는 ⚙️ 관리 › 담당자·권한의 **M365 간편 관리센터 담당자**에서 정합니다.', 'admin')
    ]
  },
  {
    id: 'rooms',
    feature: 'rooms',
    title: '특별실 예약은 이렇게 씁니다',
    lines: [
      L('특별실을 고르고 주를 넘기며 빈 칸(**+ 예약**)을 누르면 예약됩니다. 같은 날 이어지는 교시와 매주 반복도 한 번에 잡을 수 있습니다.'),
      L('다른 선생님이 먼저 잡은 칸은 예약되지 않습니다. 두 분이 동시에 눌러도 한 분만 들어갑니다.'),
      L('내 예약은 칸의 ✕ 또는 **내 예약** 탭에서 취소합니다.'),
      L('관리자는 다른 선생님의 예약도 취소할 수 있고, 취소하면 예약한 선생님께 1:1 채팅으로 알립니다.', 'admin'),
      L('특별실 이름·설명과 하루 교시 수는 관리자가 **특별실 설정** 탭에서 정합니다.', 'admin')
    ]
  },
  {
    id: 'survey',
    feature: 'survey',
    title: '이렇게 씁니다',
    ordered: true,
    lines: [
      L('Forms의 **응답** 탭에서 **Excel에서 열기**로 응답 엑셀을 받습니다. 엑셀이 웹에서 열리면 **파일 › 다른 이름으로 저장 › 복사본 다운로드**로 내려받으세요.'),
      L("받은 엑셀을 아래에 올리면 학생 계정 메일(또는 '학번' 질문, 이름)로 학생을 찾아 반별로 나누고, 반마다 응답하지 않은 학생을 셉니다."),
      L(
        '**저장하고 보내기**를 누르면 반 폴더(17. 학생보고서 › 학년도 › 반 › 설문 이름)에 우리 반 응답 엑셀을 저장하고 담임 선생님께 1:1 채팅으로 알립니다. 담임 선생님은 **우리 반 › 보고서** 탭에서도 받을 수 있습니다.'
      ),
      L('설문이 진행 중이면 나중에 새 응답 엑셀로 다시 보내세요. 같은 설문 이름이면 반 파일이 새것으로 바뀝니다.')
    ],
    foot: "학생이 학교 계정으로 로그인해 응답하는 설문('조직 내 사용자만 응답')이면 가장 정확합니다. 같은 학생이 여러 번 냈으면 가장 늦게 낸 응답만 셉니다. 학번과 이름이 다른 응답은 따로 확인하도록 보여 드립니다."
  }
];

export function guideDef(id: string): IGuideDef | undefined {
  return GUIDES.find((g) => g.id === id);
}

/** 기본값 위에 관리자가 고친 것을 얹는다(고친 칸만 바뀜) */
export function resolveGuide(id: string, texts?: ITexts): IGuideDef | undefined {
  const d = guideDef(id);
  if (!d) return undefined;
  const o = (texts && texts.guides && texts.guides[id]) || {};
  return {
    ...d,
    title: o.title !== undefined && o.title.trim() ? o.title : d.title,
    intro: o.intro !== undefined ? o.intro : d.intro,
    foot: o.foot !== undefined ? o.foot : d.foot,
    lines: o.lines !== undefined ? o.lines : d.lines
  };
}

/** 이 사람에게 보일 줄 */
export function visibleLines(lines: IGuideLine[], ctx: { admin: boolean; manager: boolean; visible?: (feature: string) => boolean }): IGuideLine[] {
  return lines.filter((l) => {
    if (!l.text.trim()) return false;
    if (l.who === 'admin' && !ctx.admin) return false;
    if (l.who === 'managers' && !(ctx.admin || ctx.manager)) return false;
    if (l.who === 'managerOnly' && !ctx.manager) return false;
    if (l.feature && ctx.visible && !ctx.visible(l.feature)) return false;
    return true;
  });
}

/** '**굵게** 보통' → [{t:'굵게', b:true}, {t:' 보통'}] */
export function richParts(text: string): { t: string; b?: boolean }[] {
  const out: { t: string; b?: boolean }[] = [];
  const re = /\*\*(.+?)\*\*/g;
  let last = 0;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text)) !== null) {
    if (m.index > last) out.push({ t: text.slice(last, m.index) });
    out.push({ t: m[1], b: true });
    last = m.index + m[0].length;
  }
  if (last < text.length) out.push({ t: text.slice(last) });
  return out;
}

const sameLines = (a: IGuideLine[], b: IGuideLine[]): boolean => JSON.stringify(a) === JSON.stringify(b);

/** 기본값과 같은 칸은 빼고 저장한다(나중에 기본 글이 바뀌면 따라가도록) */
export function diffGuide(id: string, edited: IGuideText): IGuideText | undefined {
  const d = guideDef(id);
  if (!d) return undefined;
  const out: IGuideText = {};
  const title = (edited.title || '').trim();
  if (title && title !== d.title) out.title = title;
  if (edited.intro !== undefined && edited.intro.trim() !== (d.intro || '')) out.intro = edited.intro.trim();
  if (edited.foot !== undefined && edited.foot.trim() !== (d.foot || '')) out.foot = edited.foot.trim();
  if (edited.lines !== undefined) {
    const clean = edited.lines.filter((l) => l.text.trim()).map((l) => L(l.text.trim(), l.who, l.feature));
    if (!sameLines(clean, d.lines)) out.lines = clean;
  }
  return Object.keys(out).length ? out : undefined;
}

/** 설명 고치기 화면에서 고치는 안내 상자 한 개 */
export interface IGuideDraft {
  title: string;
  intro: string;
  foot: string;
  lines: IGuideLine[];
}

export function guideDraft(id: string, texts?: ITexts): IGuideDraft {
  const g = resolveGuide(id, texts);
  if (!g) return { title: '', intro: '', foot: '', lines: [] };
  return { title: g.title, intro: g.intro || '', foot: g.foot || '', lines: g.lines.map((l) => ({ ...l })) };
}

/** 설명 고치기 화면의 글 → 저장할 settings.texts(기본값과 다른 것만, 없으면 undefined) */
export function buildTexts(
  tiles: { [key: string]: ITileText },
  tileDefaults: { [key: string]: { who: string; desc: string } },
  guides: { [id: string]: IGuideDraft },
  more: { tabs?: { [feature: string]: { key: string; name: string }[] }; intros?: { [feature: string]: string }; names?: { [feature: string]: string } } = {}
): ITexts | undefined {
  const outTiles: { [key: string]: ITileText } = {};
  Object.keys(tiles).forEach((k) => {
    const d = tileDefaults[k];
    if (!d) return;
    const t = tiles[k];
    const o: ITileText = {};
    if (t.who !== undefined && t.who.trim() !== d.who) o.who = t.who.trim();
    if (t.desc !== undefined && t.desc.trim() !== d.desc) o.desc = t.desc.trim();
    if (Object.keys(o).length) outTiles[k] = o;
  });
  const outGuides: { [id: string]: IGuideText } = {};
  GUIDES.forEach((g) => {
    if (!guides[g.id]) return;
    const x = diffGuide(g.id, guides[g.id]);
    if (x) outGuides[g.id] = x;
  });
  const outTabs: { [feature: string]: ITabText } = {};
  Object.keys(more.tabs || {}).forEach((f) => {
    const x = diffTabs(f, more.tabs![f]);
    if (x) outTabs[f] = x;
  });
  const outIntros: { [feature: string]: string } = {};
  Object.keys(more.intros || {}).forEach((f) => {
    const v = more.intros![f].trim();
    if (v !== (FEATURE_INTROS[f] || '')) outIntros[f] = v;
  });
  const out: ITexts = {};
  if (Object.keys(outTiles).length) out.tiles = outTiles;
  if (Object.keys(outGuides).length) out.guides = outGuides;
  if (Object.keys(outTabs).length) out.tabs = outTabs;
  if (Object.keys(outIntros).length) out.intros = outIntros;
  // 기능 이름은 '기능 켜기·끄기'에서 고친다: 그대로 넘긴다
  if (more.names && Object.keys(more.names).length) out.names = more.names;
  return Object.keys(out).length ? out : undefined;
}

// ---------------------------------------------------------------- 기능 안 탭

export interface ITabDef {
  key: string;
  name: string;
  /** 설명 고치기에서 보여 줄 참고(누구에게 보이는지) */
  note?: string;
  /** 나중에 더한 탭: 관리자가 저장한 순서에 없으면 이 탭 바로 뒤에 넣는다 */
  after?: string;
}

/** 기능마다 탭 기본 이름·순서. 화면 코드는 key로 탭을 찾으므로 key는 바꾸면 안 된다 */
export const FEATURE_TABS: { [feature: string]: ITabDef[] } = {
  chat: [
    { key: 'bulk', name: '여러 선생님께 보내기' },
    { key: 'direct', name: '1:1 대화' },
    { key: 'circular', name: '회람 확인', note: '관리 › 기능 켜기·끄기의 회람 확인을 따라 보임', after: 'direct' },
    { key: 'poll', name: '투표', note: '받은 투표·내가 만든 투표' }
  ],
  upload: [
    { key: 'upload', name: '보고서 올리기' },
    { key: 'history', name: '내가 올린 기록', note: '뒤에 (건수)가 붙음' },
    { key: 'survey', name: '설문 결과 모으기', note: '관리 › 기능 켜기·끄기의 설문 결과 모으기를 따라 보임' }
  ],
  homeroom: [
    { key: 'list', name: '활동별 보고서' },
    { key: 'matrix', name: '학생별 제출 현황' }
  ],
  lookup: [
    { key: 'student', name: '학생 찾기' },
    { key: 'class', name: '반별 조회' },
    { key: 'course', name: '분반 명단' },
    { key: 'grid', name: '이동반 편성표' },
    { key: 'status', name: '분반 현황' },
    { key: 'overview', name: '한눈에 보기' },
    { key: 'homeroom', name: '담임 명단' }
  ],
  schedule: [
    { key: 'teacher', name: '교사 시간표' },
    { key: 'class', name: '반 시간표' },
    { key: 'free', name: '빈 시간 찾기' },
    { key: 'cover', name: '보강 가능한 선생님' }
  ],
  classChange: [
    { key: 'change', name: '수업 변경 안내' },
    { key: 'exam', name: '시험 감독 알림', note: '관리자·담당자에게만 보임' }
  ],
  enrollment: [
    { key: 'view', name: '학적변동 현황' },
    { key: 'input', name: '학적변동 입력', note: '입력 담당자에게만 보임' }
  ],
  duty: [
    { key: 'mine', name: '내 당번' },
    { key: 'table', name: '당번표' },
    { key: 'requests', name: '변경 요청 처리', note: '관리자·담당자에게만 보임' },
    { key: 'plan', name: '당번 정하기', note: '관리자·담당자에게만 보임' },
    { key: 'notice', name: '안내 보내기', note: '관리자·담당자에게만 보임' }
  ],
  myclass: [
    { key: 'timetable', name: '시간표', note: '담임에게만 보임' },
    { key: 'students', name: '학생', note: '담임에게만 보임' },
    { key: 'reports', name: '보고서', note: '담임에게만 보임' },
    { key: 'teachers', name: '수강·선생님', note: '담임에게만 보임' },
    { key: 'notify', name: '출결·학적 알림', note: '담임에게만 보임' },
    { key: 'asks', name: '세특 부탁 현황', note: '담임에게만 보임' },
    { key: 'password', name: '계정 비밀번호', note: '담임에게만 보임' },
    { key: 'chat', name: '채팅 보내기', note: '담임에게만 보임' }
  ],
  circular: [
    { key: 'inbox', name: '받은 회람', note: '뒤에 (확인할 건수)가 붙음' },
    { key: 'sent', name: '보낸 회람', note: '뒤에 (건수)가 붙음' },
    { key: 'new', name: '✏️ 새 회람' }
  ],
  training: [
    { key: 'mine', name: '내 연수', note: '뒤에 (아직 안 낸 필수 연수 건수)가 붙음' },
    { key: 'manage', name: '연수 관리', note: '관리자·부서 담당자에게만 보임' },
    { key: 'depts', name: '⚙️ 부서·담당자', note: '관리자에게만 보임' }
  ],
  m365: [
    { key: 'change', name: '계정 바꾸기' },
    { key: 'enroll', name: '🔄 학적변동 계정', note: '전입·전출·자퇴·휴학 학생 계정 할 일' },
    { key: 'groupMembers', name: '그룹 회원 빼기', note: '그룹을 골라 회원을 보고 뺄 사람을 고름' },
    { key: 'newUser', name: '계정 만들기' },
    { key: 'newGroup', name: '그룹 만들기/삭제', note: '그룹을 만들거나 지움(Microsoft 365 그룹은 30일 안 되살리기)' },
    { key: 'log', name: '기록·되돌리기', note: '뒤에 (기록 수)가 붙음' }
  ],
  rooms: [
    { key: 'book', name: '예약하기' },
    { key: 'mine', name: '내 예약' },
    { key: 'setup', name: '⚙️ 특별실 설정', note: '관리자에게만 보임' }
  ],
  admin: [
    { key: 'people', name: '담당자·권한' },
    { key: 'features', name: '기능 켜기·끄기' },
    { key: 'texts', name: '설명 고치기' },
    { key: 'tabs', name: '탭 순서·이름' },
    { key: 'teachers', name: '선생님 명단' },
    { key: 'dutyPool', name: '지도 당번 선생님' },
    { key: 'subjects', name: '교과·부서 묶음' },
    { key: 'homonyms', name: '같은 이름 선생님' },
    // 2.1.0: 부서별 편의 기능(부서 공간) 켜기·끄기·인원·부서 관리자
    { key: 'deptSpaces', name: '부서 공간', after: 'homonyms' },
    { key: 'polls', name: '모든 투표' },
    { key: 'files', name: '파일·연결' },
    { key: 'yearList', name: '새 학년도 체크리스트' },
    { key: 'newYear', name: '새 학년도·학생 자료' },
    // 1.97.1: 메일 그룹 자동 실행(mailRunner) 탭을 실행기 자동 작업 안으로 합침
    { key: 'runnerTasks', name: '실행기 자동 작업', after: 'newYear' },
    { key: 'academic', name: '학사력 일정 넣기' },
    { key: 'auto', name: '알림·자동화' },
    { key: 'log', name: '사용 기록' },
    { key: 'home', name: '처음 화면 공지' },
    { key: 'check', name: '점검·정보' }
  ]
};

/** 관리자가 정한 순서·이름을 얹은 탭 목록(모르는 key는 버리고, 빠진 탭은 기본 순서대로 뒤에) */
export function featureTabs(feature: string, texts?: ITexts): { key: string; name: string }[] {
  const defs = FEATURE_TABS[feature] || [];
  const t = (texts && texts.tabs && texts.tabs[feature]) || {};
  const order = (t.order || []).filter((k, i, a) => defs.some((d) => d.key === k) && a.indexOf(k) === i);
  // 저장한 순서에 없는 탭은 뒤에 붙인다. 나중에 더한 탭(after)은 정해 둔 탭 바로 뒤에(예: 회람 확인은 1:1 대화 뒤)
  const keys = order.slice();
  defs.forEach((d) => {
    if (keys.indexOf(d.key) >= 0) return;
    const at = d.after ? keys.indexOf(d.after) : -1;
    keys.splice(at < 0 ? keys.length : at + 1, 0, d.key);
  });
  return keys.map((k) => {
    const d = defs.find((x) => x.key === k)!;
    const n = t.names && t.names[k];
    return { key: k, name: n && n.trim() ? n.trim() : d.name };
  });
}

/** 처음 열릴 탭 = 보이는 탭 중 맨 앞 */
export function firstTab(feature: string, texts?: ITexts, show?: { [key: string]: boolean }): string {
  const list = featureTabs(feature, texts).filter((t) => !show || show[t.key] !== false);
  return list.length ? list[0].key : (FEATURE_TABS[feature] || [{ key: '' }])[0].key;
}

/** 설명 고치기 화면의 탭 목록 → 저장할 값(기본과 같으면 undefined) */
export function diffTabs(feature: string, draft: { key: string; name: string }[]): ITabText | undefined {
  const defs = FEATURE_TABS[feature] || [];
  const out: ITabText = {};
  const order = draft.map((t) => t.key);
  if (order.join() !== defs.map((d) => d.key).join()) out.order = order;
  const names: { [key: string]: string } = {};
  draft.forEach((t) => {
    const d = defs.find((x) => x.key === t.key);
    if (d && t.name.trim() && t.name.trim() !== d.name) names[t.key] = t.name.trim();
  });
  if (Object.keys(names).length) out.names = names;
  return Object.keys(out).length ? out : undefined;
}

// ---------------------------------------------------------------- 기능 화면 맨 위 소개 글

/** 관리자가 바꾼 기능 이름(없으면 기본 이름) */
export function featureName(feature: string, fallback: string, texts?: ITexts): string {
  const o = texts && texts.names && texts.names[feature];
  return o && o.trim() ? o.trim() : fallback;
}

export function featureIntro(feature: string, texts?: ITexts): string {
  const o = texts && texts.intros && texts.intros[feature];
  return o !== undefined ? o : FEATURE_INTROS[feature] || '';
}
