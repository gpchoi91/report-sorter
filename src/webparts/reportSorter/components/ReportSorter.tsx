import * as React from 'react';
import { directKey, readSchoolCalendar } from '../services/academicSync';
import { setDirectCalendar } from '../services/schoolCal';
import { myDepts } from '../services/training';
import { DigestButton } from './DigestButton';
import { REPAIR_ASK, readJson, repairResultText, repairUserFile, userCanSave, userFileBroken, userGet, userSaveFailed, userSaveProblem, userSet } from '../services/store';
import { migrateLegacySaved } from '../services/savedMsgs';
import { featureLink } from '../services/enrollment';
import { dailyDigestRefresh } from '../services/todayDigest';
import { MessageBar, MessageBarType, Spinner, SpinnerSize, Link, ThemeProvider, createTheme, Theme } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IReportSorterProps } from './IReportSorterProps';
import { DEFAULT_CONFIG, IAppData, REQUEST_AUTO_OFF, dismissRoleNote, effectiveAdmins, onRoleNote, roleNoteInfo, fileLink, FEATURE_NO_ALL, m365Managers, featureState, notYetLive, isM365Manager, isCaManager, isTtManager, loadAppData, nameOnlyAdminMatch, needsRequestAutoOff, orderFeatures, saveSettingsAs, settingsUnavailable } from '../services/config';
import { friendlyError } from '../services/graph';
import { AdminView, DEFAULT_SOON } from './AdminView';
import { shortName } from '../services/classify';
import { ACCOUNTS_LOADING, ACCOUNTS_LOADING_MSG, HOMONYM_ME_MSG, HOMONYM_SHARED_MSG, HOMONYM_TAG, ISchoolAccounts, accountsReady, myTeacherName } from '../services/names';
import { homeAccess, homeHomonymLines, readSchoolAccounts } from '../services/access';
import { loadTeacherList, teacherSource } from '../services/teachers';
import { SchoolAccountsContext } from './useSchoolAccounts';
import { UploadView } from './UploadView';
import { HomeroomView } from './HomeroomView';
import { MyClassView } from './MyClassView';
import { LookupView } from './LookupView';
import { SendChatView } from './SendChatView';
import { pollIdFromArg } from '../services/poll';
import { isSub, parentOf, subStateKey, subTabState } from '../services/subFeatures';
import { belongsTo, SINGLE_APPS, singleLink } from '../services/singleApp';
import { ScheduleView } from './ScheduleView';
import { ClassChangeView } from './ClassChangeView';
import { EnrollmentView } from './EnrollmentView';
import { DutyView } from './DutyView';
import { TrainingView } from './TrainingView';
import { M365CenterView } from './M365CenterView';
import { RoomsView } from './RoomsView';
import { TodayCard, TODAY_BOXES } from './TodayCard';
import { SetukAskBox } from './SetukAskBox';
import { EnrollTodoBox } from './EnrollTodoBox';
import { Sheet } from './Sheet';
import { useDragSort } from './DragSort';
import { cleanKeys, homeOrder, nextMyOrder, tileSizeOf } from '../services/homeTiles';
import { FeedbackButton } from './Feedback';
import { LOGO_URI } from './logo';
import { tileVars } from './tint';
import { CloudBank, CloudCalf, CloudSky } from './CloudCalf';
import { AskHelperLink, Guide, GuideContext, HelpToggle, Rich } from './Guide';
import { isoDate } from '../services/dates';
import { featureName } from '../services/guides';
import { IDeptData, cleanDept, deptBadge, deptFile, myDeptSpaces, openableDept, openedByDept } from '../services/deptSpace';
import { DeptSpaceView } from './DeptSpaceView';
import { WeeklyPlanView } from './WeeklyPlanView';
import { useConfirm, useSaveConfirm } from './Confirm';
import { ViewBoundary } from './ViewBoundary';
import { VolunteerView } from './VolunteerView';
import { VolunteerBox } from './VolunteerBox';
import { askStay, stayWhy } from './useLeaveGuard';
import { dialogFooterStyles } from './dialogStyles';
import { appVersionLabel } from '../services/version';

/** 시간표 짜기는 관리자가 열 때만 받는다(다른 선생님이 받는 앱이 커지지 않게) */
const TtMakeView = React.lazy(() => import(/* webpackChunkName: 'tt-make' */ './TtMakeView'));
/** 반 배정도 관리자와 담당자가 열 때만 받는다 */
const ClassAssignView = React.lazy(() => import(/* webpackChunkName: 'class-assign' */ './ClassAssignView'));

type Role = 'chat' | 'classChange' | 'enrollment' | 'upload' | 'homeroom' | 'myclass' | 'lookup' | 'schedule' | 'duty' | 'circular' | 'rooms' | 'survey' | 'teamsWork' | 'training' | 'volunteer' | 'm365' | 'ttMake' | 'classAssign' | 'admin';

export const APP_NAME = '대진고 편의 기능';

/** 기능 메뉴. 새 기능은 여기에 한 줄 추가하고 아래 화면 분기만 붙이면 된다 */
/** '담당 선생님(관리자가 지정)' → 본문과 괄호 설명을 나눠, 괄호 부분은 작게 한 덩어리로(글자가 중간에서 끊겨 내려가지 않게) */
function WhoChip({ text }: { text: string }): JSX.Element {
  const m = /^(.*?)\s*\(([^()]+)\)\s*$/.exec(text.trim());
  return (
    <div className={styles.who}>
      {m ? m[1] : text}
      {m && <span className={styles.whoNote}>{m[2]}</span>}
    </div>
  );
}

const FEATURES: { key: Role; icon: string; title: string; who: string; desc: string; color: string; managersOnly?: boolean }[] = [
  {
    key: 'chat',
    icon: '💬',
    title: '선생님께 채팅 보내기',
    who: '모든 선생님',
    desc: '부서·담임·부장 묶음으로 선생님을 골라 메시지와 파일을 한 분씩 1:1 Teams 채팅으로 보냅니다. 한 선생님과 주고받은 대화를 보며 바로 답할 수도 있습니다.',
    color: '#27639f'
  },
  {
    key: 'classChange',
    icon: '📅',
    title: '수업 변경·시험 감독 안내',
    who: '수업 변경·시험 감독 담당 선생님(관리자가 지정)',
    desc: '보강·수업변경 엑셀을 올리면 시간표가 바뀌는 선생님과 담임 선생님께 1:1 채팅으로 알리고, 당일 아침에 다시 알려 줍니다. 시험 감독 알림 탭에서는 감독배정표로 시험 날 아침 감독 채팅을 보냅니다.',
    color: '#6349b0',
    managersOnly: true
  },
  {
    key: 'upload',
    icon: '📤',
    title: '보고서 올리기',
    who: '활동을 진행한 선생님',
    desc: '학생 보고서(hwp, hwpx, 엑셀, zip, 폴더)를 올리면 반별로 나눠 저장하고 담임 선생님께 알려 줍니다.',
    color: '#24704d'
  },
  {
    key: 'volunteer',
    icon: '🤝',
    title: '봉사활동 기록하기',
    who: '봉사활동을 맡은 선생님',
    desc: '봉사활동 내용과 학생을 올리면 담임 선생님께 나이스에 넣을 내용을 알려 줍니다. 확인서(hwp, hwpx, PDF, 사진)를 올려 채울 수도 있습니다.',
    color: '#a93a62'
  },
  {
    key: 'homeroom',
    icon: '📥',
    title: '보고서 확인하기',
    who: '담임 선생님',
    desc: '우리 반 학생이 낸 보고서를 활동별로 보고, 누가 냈는지 확인하고, zip으로 내려받습니다.',
    color: '#27639f'
  },
  {
    key: 'myclass',
    icon: '🏫',
    title: '우리 반',
    who: '담임 선생님',
    desc: '우리 반 시간표·학생 정보·수업 선생님을 보고, 결석·조퇴·전출·전학을 그 시간 선생님께 알립니다. 전출·전학 학생의 세특 작성도 함께 부탁합니다.',
    color: '#7d5a00'
  },
  {
    key: 'lookup',
    icon: '📚',
    title: '수업·분반 조회',
    who: '모든 선생님',
    desc: '학생별 시간표, 반별 수업, 분반(이동반) 명단을 찾아보고 학생 이름·MS 계정을 한 번에 복사합니다.',
    color: '#a44a22'
  },
  {
    key: 'schedule',
    icon: '🗓️',
    title: '시간표 확인',
    who: '모든 선생님',
    desc: '선생님별·반별 주간 시간표를 봅니다. 강의실이나 선생님 이름을 누르면 그 시간표로 넘어갑니다.',
    color: '#6349b0'
  },
  {
    key: 'enrollment',
    icon: '🗂️',
    title: '학적변동',
    who: '모든 선생님(입력은 담당 선생님)',
    desc: '전입·전출·자퇴 등 학적변동 학생을 반·이름으로 찾아보고, 학년별·학급별 인원 변화를 확인합니다.',
    color: '#7d5a00'
  },
  {
    key: 'duty',
    icon: '🦺',
    title: '지도 당번',
    who: '모든 선생님(정하기·처리는 담당 선생님)',
    desc: '경건반 감독·중식지도·아침 정문지도 당번을 확인하고, 사정이 생기면 변경을 요청합니다. 담당자가 수락하면 당번표가 바뀝니다.',
    color: '#a44a22',
    managersOnly: true
  },
  {
    key: 'circular',
    icon: '📢',
    title: '회람 확인',
    who: '모든 선생님',
    desc: '공문·안내를 회람으로 돌리고 누가 읽고 확인했는지 한눈에 봅니다. 확인하지 않은 선생님께만 다시 알립니다.',
    color: '#a93a62'
  },
  {
    key: 'rooms',
    icon: '🔬',
    title: '특별실 예약',
    who: '모든 선생님',
    desc: '과학실·컴퓨터실 같은 특별실을 요일·교시로 예약합니다. 먼저 잡은 칸은 다른 선생님이 잡을 수 없습니다.',
    color: '#24704d'
  },
  {
    key: 'survey',
    icon: '📊',
    title: '설문 결과 모으기',
    who: '설문을 받은 선생님',
    desc: 'Forms 응답 엑셀을 올리면 반별로 나눠 담임 선생님께 보내고, 반마다 아직 응답하지 않은 학생을 알려 줍니다.',
    color: '#6349b0'
  },
  {
    key: 'teamsWork',
    icon: '📘',
    title: '팀즈 과제에서 가져오기',
    who: '활동을 진행한 선생님',
    desc: '팀즈 수업 팀 과제로 받은 학생 보고서를 내려받지 않고 바로 반별로 나눠 담임 선생님께 보냅니다.',
    color: '#27639f'
  },
  {
    key: 'training',
    icon: '📜',
    title: '연수증 제출',
    who: '모든 선생님(연수 등록은 부서 담당자)',
    desc: '부서에서 안내한 필수·선택 연수를 확인하고 연수증(PDF)을 올립니다. 담당자는 선생님별 제출 현황을 보고 안 낸 분께 알립니다.',
    color: '#7d5a00'
  },
  {
    key: 'm365',
    icon: '🧰',
    title: 'M365 간편 관리센터',
    who: '관리자·담당자',
    desc: '학교 Microsoft 365 계정을 골라 그룹·라이선스·연락처·관리자·비밀번호·로그인을 한 번에 바꾸고, 계정과 그룹을 만듭니다. 바꾸기 전 값은 기록에 남아 되돌릴 수 있습니다.',
    color: '#24704d',
    managersOnly: true
  },
  {
    key: 'ttMake',
    icon: '🧩',
    title: '시간표 짜기',
    who: '관리자·담당자',
    desc: '선생님별 수업 시수와 조건을 넣으면 새 학기 시간표를 자동으로 짜고, 손으로 고친 뒤 엑셀로 받습니다. 지금 쓰는 시간표는 바뀌지 않습니다.',
    color: '#6349b0',
    managersOnly: true
  },
  {
    key: 'classAssign',
    icon: '🏫',
    title: '반 배정',
    who: '관리자·담당자',
    desc: '새 학년 학생을 일반반과 과중반으로 따로, 성적이 고르게 나눕니다. 분리할 학생과 같은 반에 둘 학생을 지키고, 손으로 고친 뒤 새 학번이 든 엑셀로 받습니다.',
    color: '#27639f',
    managersOnly: true
  },
  {
    key: 'admin',
    icon: '⚙️',
    title: '관리',
    who: '관리자',
    desc: '담당자·권한, 기능 켜기·끄기, 선생님 명단, 파일 연결, 사용 기록, 처음 화면 공지를 한곳에서 관리합니다.',
    color: '#6349b0',
    managersOnly: true
  }
];

/** 타일 글 기본값(⚙️ 관리 › 설명 고치기의 '기본으로') */
const TILE_DEFAULTS: { [key: string]: { who: string; desc: string } } = {};
FEATURES.forEach((f) => (TILE_DEFAULTS[f.key] = { who: f.who, desc: f.desc }));
const FEATURE_TITLES: { [key: string]: string } = {};
FEATURES.forEach((f) => (FEATURE_TITLES[f.key] = f.title));


/** 앱 안 Fluent 부품 공통 모양(테마로 한 번에): 대화상자 단추 줄 */
const APP_COMPONENT_STYLES = { DialogFooter: { styles: dialogFooterStyles } };
/** 앱 바깥 층(대화상자·펼침 목록)에도 앱과 같은 글꼴·둥글기(2.4.40) */
const APP_FONT = { fontFamily: "'Cloud Emoji', 'NanumSquareRound', 'Pretendard', 'Segoe UI', 'Malgun Gothic', 'Apple SD Gothic Neo', sans-serif" };
const APP_EFFECTS = { roundedCorner2: '14px', roundedCorner4: '18px', roundedCorner6: '22px' };

// Teams 다크 테마에 맞춘 Fluent UI 색
const darkTheme: Theme = createTheme({
  isInverted: true,
  palette: {
    themePrimary: '#a9ccff',
    themeLighterAlt: '#1f2747',
    themeLighter: '#323d6b',
    themeLight: '#3a4781',
    themeTertiary: '#6f8fc4',
    themeSecondary: '#93b9f0',
    themeDarkAlt: '#b8d5ff',
    themeDark: '#c7deff',
    themeDarker: '#dbe9ff',
    neutralLighterAlt: '#303a65',
    neutralLighter: '#39446f',
    neutralLight: '#46527f',
    neutralQuaternaryAlt: '#4f5b88',
    neutralQuaternary: '#5a6694',
    neutralTertiaryAlt: '#7682ad',
    neutralTertiary: '#bdc6e3',
    neutralSecondary: '#ccd4ee',
    neutralPrimaryAlt: '#dfe5f8',
    neutralPrimary: '#f2f5ff',
    neutralDark: '#f7f9ff',
    black: '#ffffff',
    white: '#2c355d'
  },
  semanticColors: { inputBorder: '#8391bd', smallInputBorder: '#8391bd', inputBorderHovered: '#a9ccff' },
  defaultFontStyle: APP_FONT,
  effects: APP_EFFECTS,
  components: APP_COMPONENT_STYLES
});
const lightTheme: Theme = createTheme({
  palette: {
    themePrimary: '#336fbb',
    themeLighterAlt: '#f4f9ff',
    themeLighter: '#e4f0fd',
    themeLight: '#c9dff7',
    themeTertiary: '#8fb8e6',
    themeSecondary: '#4a82c9',
    themeDarkAlt: '#2c63a9',
    themeDark: '#28609f',
    themeDarker: '#1f4c80',
    neutralLighterAlt: '#f6faff',
    neutralLighter: '#eff5fc',
    neutralLight: '#e1ebf6',
    neutralQuaternaryAlt: '#d3e1f0',
    neutralQuaternary: '#c7d7e9',
    neutralTertiaryAlt: '#bccde1',
    neutralTertiary: '#8b9ab4',
    neutralSecondary: '#56627f',
    neutralPrimaryAlt: '#404d6b',
    neutralPrimary: '#33405e',
    neutralDark: '#26314c',
    black: '#1b2540'
  },
  // 입력칸 테두리는 흰 바탕과 3:1, 링크 글자는 옅은 하늘 바탕에서도 4.5:1 이상
  semanticColors: { inputBorder: '#7f97b5', smallInputBorder: '#7f97b5', inputBorderHovered: '#336fbb', link: '#28609f', linkHovered: '#1f4c80' },
  defaultFontStyle: APP_FONT,
  effects: APP_EFFECTS,
  components: APP_COMPONENT_STYLES
});
/** 괄호 바로 뒤 조사가 다음 줄로 떨어지지 않게(예: '폴더)를') 글자 잇기 표시를 넣는다 */
const joinParen = (t: string): string => t.replace(/\)(?=[가-힣])/g, ')\u2060');

/** 손가락으로 쓰는 화면(손잡이만 끌림: CSS의 any-pointer: coarse와 같게) */
const touchUi = (): boolean => {
  try {
    return typeof window !== 'undefined' && !!window.matchMedia && window.matchMedia('(any-pointer: coarse)').matches;
  } catch {
    return false;
  }
};

/** 휴대폰처럼 좁은 화면 */
const narrowScreen = (): boolean => {
  try {
    return typeof window !== 'undefined' && !!window.matchMedia && window.matchMedia('(max-width: 600px)').matches;
  } catch {
    return false;
  }
};

export const ROLE_KEY = 'reportSorter.role';
/** 열어 둔 부서 공간(부서 id) */
export const DEPT_KEY = 'reportSorter.dept';


/**
 * 권한 명단 안내 막대(관리자·담당자·기본 관리자에게만, R1U-12). 파일 권한 맞추기 결과가 나중에 와도 다시 그린다.
 * 닫으면 같은 종류의 안내는 이 기기에서 다시 띄우지 않는다: 권한이 멈춘 상태는 하루, 나머지는 7일(R2U-4).
 */
function RoleNoteBar(props: { me: IAppData['me'] }): React.ReactElement {
  const [, setTick] = React.useState(0);
  React.useEffect(() => onRoleNote(() => setTick((n) => n + 1)), []);
  const note = roleNoteInfo(props.me);
  if (!note) return <></>;
  return (
    <MessageBar
      messageBarType={MessageBarType.warning}
      isMultiline
      onDismiss={() => dismissRoleNote(note.key)}
      dismissButtonAriaLabel={note.days <= 1 ? '하루 동안 닫기' : `${note.days}일 동안 닫기`}
    >
      (관리자·담당자에게만 보임) {note.text}
    </MessageBar>
  );
}

export default function ReportSorter(props: IReportSorterProps): React.ReactElement {
  const [data, setData] = React.useState<IAppData | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  // 바로가기: 'circular:회람번호'처럼 기능 뒤에 열 항목이 붙을 수 있다
  // 'chat:poll:번호'처럼 뒤에 ':'가 더 있을 수 있어 첫 ':'에서만 나눈다
  // 「채팅 보내기」처럼 기능 하나만 여는 전용 앱: 그 기능의 바로가기만 따르고 나머지는 버린다
  const only = props.only;
  const linkRaw = singleLink(only, props.initialFeature || '');
  const linkCut = linkRaw.indexOf(':');
  const linkFeature = linkCut >= 0 ? linkRaw.slice(0, linkCut) : linkRaw;
  const linkArg = linkCut >= 0 ? linkRaw.slice(linkCut + 1) : '';
  // 링크로 열었는데 열 수 없는 기능일 때 처음 화면에 한 줄 안내
  const [linkNote, setLinkNote] = React.useState<string | undefined>(() =>
    linkFeature && linkFeature !== 'today' && linkFeature !== 'dept' && linkFeature !== 'weekly' && !FEATURES.some((f) => f.key === linkFeature) ? '링크의 기능을 찾지 못해 처음 화면을 열었습니다.' : undefined
  );
  const [role, setRole] = React.useState<Role | undefined>(() => {
    // 전용 앱은 늘 그 기능(처음 화면 없음)
    if (only) return only;
    // 채널 알림의 바로가기로 열면 그 기능으로 바로 간다(탭으로 옮긴 기능은 부모 기능으로)
    if (linkFeature && isSub(linkFeature)) return parentOf(linkFeature) as Role;
    if (linkFeature && FEATURES.some((f) => f.key === linkFeature)) return linkFeature as Role;
    // 'today' = 처음 화면의 오늘 한눈에, 'dept:{id}' = 부서 공간
    if (linkFeature === 'today' || linkFeature === 'dept' || linkFeature === 'weekly') return undefined;
    try {
      const saved = sessionStorage.getItem(ROLE_KEY) || '';
      return (parentOf(saved) as Role) || undefined;
    } catch {
      return undefined;
    }
  });
  // 부서 공간(2.1.0): 열린 부서 id. 바로가기 'dept:{id}'로도 연다
  const [deptOpen, setDeptOpenRaw] = React.useState<string | undefined>(() => {
    if (only) return undefined;
    if (linkFeature === 'dept') {
      try {
        sessionStorage.removeItem(ROLE_KEY);
      } catch {
        /* 무시 */
      }
      return linkArg || undefined;
    }
    if (linkFeature) return undefined;
    try {
      return sessionStorage.getItem(DEPT_KEY) || undefined;
    } catch {
      return undefined;
    }
  });
  // 주간 업무 계획(처음 화면의 고정 버튼, 바로가기 'weekly:{월요일}'). 기능 목록에 넣지 않아 숨기기·순서 바꾸기가 안 된다
  const [weeklyOpen, setWeeklyOpen] = React.useState<boolean>(() => !only && linkFeature === 'weekly');
  const weeklyWeek = linkFeature === 'weekly' && /^\d{4}-\d{2}-\d{2}$/.test(linkArg) ? linkArg : undefined;
  // 부서 관리 화면에 저장하지 않은 변경이 있으면 위쪽 '← 처음 화면'으로 나갈 때 묻는다
  const deptDirty = React.useRef(false);
  const weeklyDirty = React.useRef(false);
  const clearWeeklyDirty = (): void => {
    weeklyDirty.current = false;
  };
  const [askLeave, leaveConfirmEl] = useConfirm();
  const [askSaveLeave, saveLeaveConfirmEl] = useSaveConfirm();
  const weeklySave = React.useRef<(() => Promise<boolean>) | undefined>();
  const clearDeptDirty = (): void => {
    deptDirty.current = false;
  };
  /** 부서 공간에 등록한 기능으로 연 기능: 돌아갈 부서 */
  const [backDept, setBackDept] = React.useState<string | undefined>();
  const setDeptOpen = (id: string | undefined): void => {
    setDeptOpenRaw(id);
    try {
      if (id) sessionStorage.setItem(DEPT_KEY, id);
      else sessionStorage.removeItem(DEPT_KEY);
    } catch {
      /* 무시 */
    }
  };
  /** 부모 기능 안에서 처음 열 탭(바로가기·관리 화면 '열기 →'로 탭으로 옮긴 기능을 열 때). n = 같은 탭을 다시 열 때도 바뀌게 */
  // M365 간편 관리센터를 특정 탭으로 열기(처음 화면 학적변동 칸·채팅 바로가기 'm365:enroll')
  const [m365Tab, setM365Tab] = React.useState<{ key: string; n: number } | undefined>(() => (linkFeature === 'm365' && linkArg ? { key: linkArg, n: 0 } : undefined));
  /** 처음 화면 봉사활동 칸에서 우리 반 › 봉사활동 탭, 내가 기록한 활동으로 열 때 */
  const [classTab, setClassTab] = React.useState<{ key: string; n: number } | undefined>();
  const [volMine, setVolMine] = React.useState(false);
  const [subTab, setSubTab] = React.useState<{ key: string; n: number } | undefined>(() => (linkFeature && isSub(linkFeature) ? { key: linkFeature, n: 0 } : undefined));

  const load = React.useCallback(() => {
    setError(undefined);
    // 전용 앱은 처음 화면으로 가지 않아 '못 엶' 안내가 남으므로 다시 읽을 때 지운다(다시 못 열면 또 채워짐)
    if (props.only) setLinkNote(undefined);
    setData(undefined);
    loadAppData(props.graph, props.config)
      .then(setData)
      .catch((e: Error) => setError(friendlyError(e)));
  }, [props.graph, props.config]);

  React.useEffect(load, [load]);

  // 학교 계정 목록: 앱 시작 때 한 번 읽어 세션 동안 모든 권한 판정에 같게 쓴다(I1·I2·C2). 읽는 중에는 이름만 적힌 항목을 열지 않는다
  const [school, setSchool] = React.useState<ISchoolAccounts>(ACCOUNTS_LOADING);
  const dataReady = !!data;
  React.useEffect(() => {
    if (!data) return;
    let alive = true;
    setSchool(ACCOUNTS_LOADING);
    // 시간 제한(20초)·거부·빈 목록은 모두 '읽기 실패'로(영영 '확인 중'에 머물지 않게, 4회차 I1·C4)
    readSchoolAccounts(() => loadTeacherList(props.graph, teacherSource(props.config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName || data.me.mail || ''))
      .then((s) => alive && setSchool(s))
      .catch(() => alive && setSchool(accountsReady(undefined)));
    return () => {
      alive = false;
    };
  }, [dataReady]);

  // 학교 학사력 바로 읽기(1.84.0): 학사력 계정이 정해져 있으면 이번 주 학사일정·당번 비고·아침 채팅이 Graph로 바로 읽는다(못 읽으면 ICS·학사력.json)
  // SharePoint(SPFx) 빌드는 추가 권한 토큰을 받지 못하므로 바로 읽기를 쓰지 않는다(예비만)
  const calKey = data && props.graph.canAskScopes ? directKey(data.settings.academicSync) : '';
  const calUser = data ? data.me.userPrincipalName || data.me.mail || '' : '';
  // 렌더 중에 정해 두어 자식 화면의 첫 읽기(effect)보다 먼저 쓰이게 한다(모듈 값만 바꾸고 화면 상태는 건드리지 않음)
  React.useMemo(() => {
    const sync = data && data.settings.academicSync;
    setDirectCalendar(calKey, calKey ? (from: string, to: string) => readSchoolCalendar(props.graph, sync, from, to, { user: calUser }) : undefined);
  }, [calKey, calUser, props.graph]);

  // 오늘 한눈에 아침 채팅: 하루 처음 앱을 연 사람이 신청한 분들 것을 앞으로 평일 5일치 맞춰 둔다
  React.useEffect(() => {
    if (!data) return;
    // 전용 앱은 아침 채팅의 '오늘 한눈에' 바로가기를 만들 수 없어(그 앱에는 처음 화면이 없음) 맞추기를 편의 기능 앱에 맡긴다
    if (only) return;
    dailyDigestRefresh({ graph: props.graph, config: props.config, data, link: featureLink(props.appLink, 'today') }).catch(() => undefined);
  }, [dataReady]);

  // 선생님마다 처음 화면에서 닫아 둔 기능(사용자 설정에 저장)
  const [myHidden, setMyHidden] = React.useState<string[]>([]);
  const [todayHidden, setTodayHidden] = React.useState<string[]>([]);
  const [mySettings, setMySettings] = React.useState(false);
  const [tileSize, setTileSize] = React.useState<'small' | 'large'>('large');
  const [myOrder, setMyOrder] = React.useState<string[]>([]);
  const tileDs = useDragSort();
  // 휴대폰/PC 구분은 화면을 연 때 한 번 정해 그 창에서 끝까지 쓴다(회전·창 크기 바꿈으로 다른 칸에 저장되지 않게)
  const [phone] = React.useState(narrowScreen);
  const arrangeBtnRef = React.useRef<HTMLButtonElement>(null);
  const firstFocus = React.useRef(false);
  const dragKeysRef = React.useRef('');
  /** 처음 화면 타일을 끌어서 옮기는 중(순서 바꾸기 모드) */
  const [arranging, setArrangingRaw] = React.useState(false);
  /** 순서 바꾸기를 시작할 때의 내 순서(취소하면 되돌림) */
  const arrangeStart = React.useRef<string[]>([]);
  /** 순서 바꾸기를 시작할 때 보이던 타일 순서(취소 단추를 보일지 정함) */
  const arrangeStartShown = React.useRef('');
  /** 키보드로 옮긴 뒤 화면 읽기 프로그램에 알릴 말 */
  const [arrangeSay, setArrangeSay] = React.useState('');
  /** 손상된 내 설정 파일 고치기(R3U-2): 고치는 중·결과(눈에 보이는 한 줄) */
  const [fixBusy, setFixBusy] = React.useState(false);
  const [fixMsg, setFixMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [askFix, fixConfirmEl] = useConfirm();
  const fixUserFile = async (): Promise<void> => {
    if (fixBusy) return;
    const go = await askFix(REPAIR_ASK, '고치기');
    if (!go) return;
    setFixBusy(true);
    setFixMsg(undefined);
    try {
      const r = await repairUserFile();
      setFixMsg(repairResultText(r));
    } finally {
      setFixBusy(false);
    }
  };
  const setArranging = (on: boolean): void => {
    if (on) {
      arrangeStart.current = myOrder;
      arrangeStartShown.current = dragKeysRef.current;
    }
    setArrangeSay(on ? (touchUi() ? '순서 바꾸기를 시작했습니다. 타일 오른쪽 손잡이를 끌어 옮기세요.' : '순서 바꾸기를 시작했습니다. 타일을 끌거나 화살표 키로 옮기세요.') : '');
    firstFocus.current = true;
    setArrangingRaw(on);
  };
  React.useEffect(() => {
    if (!data) return;
    // 휴대폰과 PC는 따로 기억한다. 고른 적 없으면 휴대폰은 이름만, PC는 설명까지
    const sz = userGet(phone ? 'tileSizePhone' : 'tileSize');
    setTileSize(tileSizeOf(sz, phone));
    setMyOrder(cleanKeys(userGet('myTileOrder')));
    setMyHidden(cleanKeys(userGet('myHiddenTiles')));
    setTodayHidden(userGet('todayHidden') || []);
    // 옛 '저장한 메시지'(개인 대화 내용)를 공용 설정 폴더에서 본인 OneDrive 앱 폴더로 옮긴다(M-3, 없으면 아무것도 안 함)
    migrateLegacySaved(props.graph).catch(() => undefined);
  }, [data]);
  const toggleBox = (k: string): void => {
    const next = todayHidden.indexOf(k) >= 0 ? todayHidden.filter((x) => x !== k) : todayHidden.concat(k);
    setTodayHidden(next);
    userSet('todayHidden', next);
  };
  const changeSize = (v: 'small' | 'large'): void => {
    setTileSize(v);
    userSet(phone ? 'tileSizePhone' : 'tileSize', v);
  };
  const saveMyOrder = (next: string[]): void => {
    setMyOrder(next);
    userSet('myTileOrder', next.length ? next : undefined);
  };
  const toggleTile = (k: string): void => {
    const next = myHidden.indexOf(k) >= 0 ? myHidden.filter((x) => x !== k) : myHidden.concat(k);
    setMyHidden(next);
    userSet('myHiddenTiles', next);
  };

  const choose = (pick: Role | undefined): void => {
    // 전용 앱은 처음 화면·다른 기능으로 가지 않는다(못 여는 경우는 화면에 안내 카드)
    if (only && !(pick && belongsTo(only, pick))) return;
    setArrangingRaw(false);
    setWeeklyOpen(false);
    // 부서 공간 타일('dept:{id}')
    if (pick && String(pick).indexOf('dept:') === 0) {
      setSubTab(undefined);
      setRole(undefined);
      setDeptOpen(String(pick).slice(5));
      try {
        sessionStorage.removeItem(ROLE_KEY);
      } catch {
        /* 무시 */
      }
      return;
    }
    setDeptOpen(undefined);
    setBackDept(undefined);
    setClassTab(undefined);
    setVolMine(false);
    // 탭으로 옮긴 기능은 부모 기능의 그 탭으로
    const sub = pick && isSub(pick) ? pick : undefined;
    setSubTab(sub ? { key: sub, n: Date.now() } : undefined);
    const r = sub ? (parentOf(sub) as Role) : pick;
    setRole(r);
    if (only) return;
    try {
      if (r) sessionStorage.setItem(ROLE_KEY, r);
      else sessionStorage.removeItem(ROLE_KEY);
    } catch {
      /* 무시 */
    }
  };

  /** 위쪽 단추(처음 화면·부서 공간)로 나가도 되는지: 저장하지 않은 것·보내는 중이면 먼저 묻는다 */
  const leaveOk = async (): Promise<boolean> => {
    // 저장하거나 보내는 중이면 다른 것보다 먼저 기다리게 한다(10분 넘게 안 끝난 일은 그래도 나갈 수 있음)
    const stuck = stayWhy() === 'busy';
    if (stuck && !(await askStay(askLeave))) return false;
    if (weeklyDirty.current) {
      const c = await askSaveLeave('주간 업무 계획에 저장하지 않은 내용이 있습니다. 처음 화면으로 나갈까요?', '나가기');
      if (c === 'cancel' || (c === 'save' && !(weeklySave.current && (await weeklySave.current())))) return false;
    }
    clearWeeklyDirty();
    if (deptDirty.current && !(await askLeave('부서 관리에서 저장하지 않은 변경이 있습니다. 저장하지 않고 나갈까요?', '나가기'))) return false;
    clearDeptDirty();
    // 다른 화면에 적던 내용. 주간 계획·부서 관리는 위에서 물었다(막 저장한 것을 한 번 더 묻지 않게)
    return stuck || askStay(askLeave, undefined, ['weekly', 'dept']);
  };
  /** 화면 안의 단추로 다른 기능을 열 때(관리·부서 공간)도 똑같이 묻고 옮긴다 */
  const leaveTo = (pick: Role, after?: () => void): void => {
    leaveOk()
      .then((ok) => {
        if (!ok) return;
        choose(pick);
        if (after) after();
      })
      .catch(() => undefined);
  };
  const goHome = async (): Promise<void> => {
    if (await leaveOk()) choose(undefined);
  };
  const goDept = async (id: string): Promise<void> => {
    if (await leaveOk()) choose(`dept:${id}` as Role);
  };
  const myName = data ? shortName(data.me.displayName) : '';
  // 권한 판정(담당자 타일·내 반·맨 위 안내)은 기능 안과 같은 학교 계정 목록으로 한곳에서(services/access.ts)
  const access = React.useMemo(() => (data ? homeAccess(props.config, data, myName, school) : undefined), [data, school, props.config, myName]);
  const admin = !!access && access.admin;
  const manager = !!access && access.classChange;
  // 없앤 담당자 요청 '바로 허락'을 새 버전을 연 누구든 한 번 모두 끈다(1.69 화면이 남은 기기에서 스스로 담당자가 되지 않게. 1.69도 선생님이 설정 파일을 썼음)
  const autoOffTried = React.useRef(false);
  React.useEffect(() => {
    if (!data || autoOffTried.current || settingsUnavailable() || !needsRequestAutoOff(data.settings)) return;
    autoOffTried.current = true;
    saveSettingsAs(props.graph, data, { ...data.settings, requestAutoApprove: REQUEST_AUTO_OFF }, 'requestAutoApprove', myName)
      // 그사이 다른 설정을 바꿨을 수 있어 이 칸만 얹는다
      .then((settings) => setData((d) => (d ? { ...d, settings: { ...d.settings, requestAutoApprove: settings.requestAutoApprove } } : d)))
      .catch(() => {
        autoOffTried.current = false;
      });
  }, [data, props.graph, myName]);
  const dutyManager = !!access && access.duty;
  // 연수 부서 담당자(숨긴 부서 포함: 그 부서 연수를 계속 관리)
  const trainingManager = !!data && myDepts(data.settings, (data.me.mail || data.me.userPrincipalName || '').trim().toLowerCase(), false, true).length > 0;
  // 같은 이름 선생님: 내가 누구인지(처음 화면 맨 위 안내 한 번)
  const myWho = React.useMemo(() => (data ? myTeacherName(data) : undefined), [data]);
  const myCls = access ? access.myClasses : [];
  // 조회·시간표의 기본 반('우리 반')도 처음 화면과 같은 판정(학교 계정 목록 반영)으로(4회차 C5·I6). 읽는 중에는 앱 자료 그대로
  const viewData = React.useMemo(
    () => (data && access && school.status !== 'loading' ? { ...data, myClass: access.myClasses[0] } : data),
    [data, access, school.status]
  );
  // 오늘 한눈에 카드가 '⚠ 같은 이름'을 보이면 맨 위 안내도 반드시 보이게(C4: 조건 통일)
  const [cardHom, setCardHom] = React.useState<{ unknown: boolean; shared: boolean }>({ unknown: false, shared: false });
  const onCardHom = React.useCallback((h: { unknown: boolean; shared: boolean }) => setCardHom((p) => (p.unknown === h.unknown && p.shared === h.shared ? p : h)), []);
  // 맨 위 같은 이름 안내(한 번만): 보기용 나·카드 상태·권한 안내(services/access.ts에서 정한 줄)
  const homLines = data
    ? homeHomonymLines({ meUnknown: !!myWho && myWho.unknown, card: cardHom, access: access ? access.notes : [], meMsg: HOMONYM_ME_MSG, sharedMsg: `${HOMONYM_TAG}: ${HOMONYM_SHARED_MSG}` })
    : [];
  /** 담당자가 있는 기능: 그 기능의 담당자인지 */
  // M365 간편 관리센터 담당자(이메일로만)
  const m365Manager = !!data && isM365Manager(data.settings, data.me.mail || data.me.userPrincipalName || '');
  const managerOf = (key: Role): boolean =>
    key === 'classChange' ? manager : key === 'duty' ? dutyManager : key === 'training' ? trainingManager : key === 'm365' ? m365Manager : key === 'ttMake' ? !!data && isTtManager(data.settings, data.me) : key === 'classAssign' ? !!data && isCaManager(data.settings, data.me) : false;
  /** 학교 계정 목록을 읽는 중이라 담당자인지 아직 모름(타일 '확인 중') */
  const pendingOf = (key: Role): boolean => !!access && (key === 'classChange' ? access.pending.classChange : key === 'duty' ? access.pending.duty : false);
  /** 타일 상태: open = 쓸 수 있음, paused = '점검 중' 회색 타일, checking = 담당자 확인 중, hidden = 안 보임 */
  const tileState = (f: (typeof FEATURES)[number]): 'open' | 'paused' | 'checking' | 'hidden' => {
    if (!data || notYetLive(f.key)) return 'hidden';
    if (f.key === 'admin') return admin ? 'open' : 'hidden';
    const st = featureState(data.settings, f.key);
    if (st.mode === 'all') return 'open';
    if (st.mode === 'managers') return admin || managerOf(f.key) ? 'open' : pendingOf(f.key) ? 'checking' : 'hidden';
    // 관리자가 고른 대로 '점검 중' 회색 타일 또는 숨김(관리자에게도 같은 모습)
    return st.hide ? 'hidden' : 'paused';
  };
  /** 관리자는 '관리자만' 기능을 열 수 있다(회색 타일의 단추나 ⚙️ 관리 › 기능 켜기·끄기에서) */
  const adminCanOpen = (key: string): boolean => {
    if (!data || !admin || key === 'admin' || notYetLive(key)) return false;
    return featureState(data.settings, key).mode === 'admin';
  };
  /** 내 부서 공간에 넣어 둔 담당자용 기능(처음 화면 타일은 그대로 숨기고 부서 공간과 바로가기 주소로 연다). '관리자만'으로 닫은 기능은 부서가 이기지 않는다 */
  const deptCanOpen = (key: string): boolean => !!data && !notYetLive(key) && featureState(data.settings, key).mode === 'managers' && openedByDept(data.settings, key, data.me);
  /** 처음 화면에서 바로 들어갈 수 있는 기능인지 */
  const homeUse = (key: string): boolean => {
    const f = FEATURES.find((x) => x.key === key);
    return !!f && (tileState(f) === 'open' || adminCanOpen(key));
  };
  /** 열 수 있는 기능인지(처음 화면이든 부서 공간이든) */
  const canUse = (key: string): boolean => homeUse(key) || deptCanOpen(key);
  /** 관리자가 정한 타일 순서(⚙️ 관리는 늘 맨 끝) */
  const tileTexts = (data && data.settings.texts && data.settings.texts.tiles) || {};
  /** 관리자가 고친 타일 글(쓰는 사람·설명)을 얹는다 */
  const withText = (f: (typeof FEATURES)[number]): (typeof FEATURES)[number] => {
    const t = tileTexts[f.key];
    const title = featureName(f.key, f.title, data && data.settings.texts);
    if (!t) return title === f.title ? f : { ...f, title };
    return { ...f, title, who: t.who !== undefined ? t.who : f.who, desc: t.desc !== undefined ? t.desc : f.desc };
  };
  const ordered = [...orderFeatures(FEATURES.filter((f) => f.key !== 'admin' && !isSub(f.key) && !notYetLive(f.key)), data && data.settings.featureOrder), ...FEATURES.filter((f) => f.key === 'admin')].map(withText);
  /** 탭으로 옮긴 기능의 상태: open = 탭이 보이고 씀, paused = 탭에 '점검 중' 안내, hidden = 탭 없음 */
  const subState = (key: string): { state: 'open' | 'paused' | 'hidden'; note?: string } => (data ? subTabState(featureState(data.settings, subStateKey(key)), admin) : { state: 'hidden' });
  // 처음 화면은 관리자 순서 위에 내 순서를 얹는다(⚙️ 관리는 늘 끝)
  const features = homeOrder(ordered, myOrder).filter((f) => tileState(f) !== 'hidden');
  const myList = features.filter((f) => f.key !== 'admin');
  // 저장할 전체 순서: 지금 나에게 안 보이는 기능(숨김·담당자만)도 자리를 지킨다
  const fullKeys = orderFeatures(ordered.filter((f) => f.key !== 'admin'), myOrder).map((f) => f.key);
  const shownTiles = features.filter((f) => myHidden.indexOf(f.key) < 0);
  // 부서 공간 타일: 켠 부서 중 내가 속한 부서(관리자는 모두)
  const myMailLower = data ? (data.me.mail || data.me.userPrincipalName || '').trim().toLowerCase() : '';
  const deptTiles = data && !only ? myDeptSpaces(data.settings, myMailLower) : [];
  // 관리자는 내 부서가 아니어도 켠 부서를 연다(관리 › 부서 공간의 '열기')
  const dept = data && deptOpen && !only ? openableDept(data.settings, deptOpen, myMailLower, admin) : undefined;
  // 처음 화면 부서 타일의 '새 공지·내 업무 확인' 표시: 처음 화면에 올 때마다 내 부서 파일을 읽는다
  const [deptDocs, setDeptDocs] = React.useState<{ [id: string]: IDeptData }>({});
  const deptIdsKey = deptTiles.map((d) => d.id).join();
  const onHome = !!data && !role && !deptOpen && !weeklyOpen;
  React.useEffect(() => {
    if (!onHome || !data || !deptIdsKey) return undefined;
    let live = true;
    deptIdsKey.split(',').forEach((id) => {
      readJson<unknown>(props.graph, data.settingsLoc, deptFile(id))
        .then((raw) => live && setDeptDocs((m) => ({ ...m, [id]: cleanDept(raw) })))
        .catch(() => undefined);
    });
    return () => {
      live = false;
    };
  }, [onHome, deptIdsKey, data && data.settingsLoc]);
  const deptDesc = (id: string, name: string): string => {
    const d = deptDocs[id];
    const seen = (userGet('deptSeen') || {})[id];
    const b = d ? deptBadge(d, myMailLower, seen) : undefined;
    const parts = b ? [b.fresh ? `📢 새 공지 ${b.fresh}개` : '', b.confirm ? '📋 내 업무를 확인해 주세요' : ''].filter(Boolean) : [];
    return parts.length ? parts.join(' · ') : `${name} 선생님만 보는 부서 공지·업무 분장`;
  };
  const backDeptName = backDept && data ? (openableDept(data.settings, backDept, myMailLower, admin) || { name: '' }).name : '';
  // 처음 화면 타일 줄: 기능 → 부서 공간 → ⚙️ 관리(늘 끝)
  const gridTiles = [
    ...shownTiles.filter((f) => f.key !== 'admin'),
    ...deptTiles.map((d) => ({ key: `dept:${d.id}` as Role, icon: d.icon, title: d.name, who: '부서 공간', desc: deptDesc(d.id, d.name), color: '#27639f' })),
    ...shownTiles.filter((f) => f.key === 'admin')
  ];
  const dragTiles = shownTiles.filter((f) => f.key !== 'admin');
  dragKeysRef.current = dragTiles.map((f) => f.key).join();
  const moveTile = (a: number, b: number): void => {
    // 옮긴 결과가 학교(관리자) 순서와 같으면 내 순서를 지워 앞으로 관리자 순서를 따라가게
    const school = ordered.filter((f) => f.key !== 'admin').map((f) => f.key);
    saveMyOrder(nextMyOrder(fullKeys, dragTiles.map((f) => f.key), a, b, school));
    if (dragTiles[a]) setArrangeSay(`‘${dragTiles[a].title}’을(를) ${dragTiles.length}개 중 ${b + 1}번째로 옮겼습니다.`);
  };
  // 옮길 타일이 둘 미만이 되면(관리자 설정·숨김 변경) 순서 바꾸기를 끝낸다
  React.useEffect(() => {
    if (arranging && dragTiles.length < 2) setArrangingRaw(false);
  }, [arranging, dragTiles.length]);
  // 키보드로 시작·끝낼 때 초점: 시작하면 첫 타일, 끝내면 '순서 바꾸기' 단추
  React.useEffect(() => {
    if (!firstFocus.current) return;
    firstFocus.current = false;
    const t = window.setTimeout(() => {
      if (arranging) {
        // 휴대폰에서 띠가 화면 맨 아래에 걸리지 않게 띠를 위로 올린다
        const bar = document.querySelector<HTMLElement>('[data-arrange-bar]');
        if (bar && bar.getBoundingClientRect().top > window.innerHeight * 0.5) bar.scrollIntoView({ block: 'start', behavior: 'smooth' });
        const m = document.querySelector<HTMLElement>('[data-grip-index="0"]');
        const g = m && m.parentElement;
        if (g) g.focus({ preventScroll: true });
      } else if (arrangeBtnRef.current) arrangeBtnRef.current.focus({ preventScroll: true });
    }, 0);
    return () => window.clearTimeout(t);
  }, [arranging]);
  // 끄는 중이 아닐 때 Esc = 순서 바꾸기 끝(끄는 중 Esc는 끌기만 취소)
  React.useEffect(() => {
    if (!arranging) return undefined;
    const onKey = (e: KeyboardEvent): void => {
      // 내 설정·메뉴 같은 창이 열려 있으면 그 창만 닫히게 둔다
      if (e.key !== 'Escape' || e.defaultPrevented || document.querySelector('[role="dialog"], .ms-Layer')) return;
      setArranging(false);
    };
    // 창(Sheet)의 Esc보다 먼저 보고 판단(창이 닫힌 뒤에 보면 열려 있었는지 모름)
    window.addEventListener('keydown', onKey, true);
    return () => window.removeEventListener('keydown', onKey, true);
  }, [arranging]);
  const feature = ordered.find((f) => f.key === role && canUse(f.key));
  // 설정 파일을 손으로 고쳐 text가 글자가 아니어도 화면이 멈추지 않게
  const rawNotice = data && data.settings.notice;
  const notice =
    rawNotice && typeof rawNotice === 'object' && typeof rawNotice.text === 'string' && rawNotice.text.trim() && (!rawNotice.until || String(rawNotice.until) >= isoDate())
      ? rawNotice
      : undefined;
  const soon = { ...DEFAULT_SOON, ...((data && data.settings.soon) || {}) };
  // 담당자가 바뀌어 더는 쓸 수 없는 기능이 저장돼 있으면 처음 화면으로
  React.useEffect(() => {
    if (!(data && role && !feature)) return;
    // 왜 처음 화면으로 왔는지 알린다(점검 중·숨김·담당자만)
    const f = FEATURES.find((x) => x.key === role);
    // 학교 계정 목록을 읽는 중이면 담당자 확인이 끝날 때까지 기다린다(확인 중에 쫓아내지 않게)
    if (f && tileState(f) === 'checking') return;
    // 담당자 판정을 못 한 까닭은 맨 위 노란 상자에 이미 있으니 '열 수 없습니다'를 또 띄우지 않는다(안내 한 번만, 4회차 D 낮음)
    const told = !!access && ((role === 'classChange' && access.denied.classChange) || (role === 'duty' && access.denied.duty));
    if (f && role !== 'admin' && told && featureState(data.settings, role).mode === 'managers') {
      // 맨 위 안내로 충분
    } else if (f && role !== 'admin') {
      const st = featureState(data.settings, role);
      // 탭으로 옮긴 기능(회람 확인 등)의 바로가기로 왔으면 그 이름도 함께
      const sf = subTab && parentOf(subTab.key) === role ? FEATURES.find((x) => x.key === subTab.key) : undefined;
      const name = sf ? `${sf.title}(${withText(f).title} 안)` : withText(f).title;
      setLinkNote(
        st.mode === 'managers'
          ? `‘${name}’은(는) 담당 선생님만 쓰는 기능이라 열 수 없습니다. 담당을 맡으셨으면 관리자에게 담당자로 지정해 달라고 말씀해 주세요.`
          : st.hide
            ? `‘${name}’은(는) 지금 열 수 없는 기능입니다.`
            : `‘${name}’은(는) 지금 점검 중이라 열 수 없습니다.${st.note ? ` ${st.note}` : ' 곧 다시 열립니다.'}`
      );
    } else if (role === 'admin') setLinkNote('관리 화면은 관리자만 열 수 있습니다.');
    choose(undefined);
  }, [data, role, feature, school.status]);
  // 열 수 없는 부서 공간(꺼짐·부서 인원 아님)이면 처음 화면으로(관리자 판정이 끝날 때까지 기다림)
  React.useEffect(() => {
    if (!data || !deptOpen || dept || role || school.status === 'loading') return;
    setLinkNote('그 부서 공간은 지금 열 수 없습니다(꺼져 있거나 부서 인원이 아닙니다).');
    setDeptOpen(undefined);
  }, [data, deptOpen, dept, role, school.status]);
  // 바로가기로 연 탭이 숨김이면 부모 기능 첫 탭 대신 처음 화면에서 알린다
  React.useEffect(() => {
    if (!(data && feature && subTab && feature.key === parentOf(subTab.key))) return;
    // 한 번만 판단(그 뒤 설정이 바뀌어 탭이 숨겨지면 기능 안에서 첫 탭으로 돌아감)
    if (subState(subTab.key).state !== 'hidden') {
      setSubTab(undefined);
      return;
    }
    const sf = FEATURES.find((x) => x.key === subTab.key);
    setLinkNote(`‘${sf ? sf.title : subTab.key}’은(는) 지금 열 수 없는 기능입니다.`);
    // 전용 앱은 처음 화면이 없으니 그 기능 첫 탭을 열고 위에 안내
    if (only) setSubTab(undefined);
    else choose(undefined);
  }, [data, feature, subTab]);

  const guideCtx = {
    texts: data && data.settings.texts,
    admin,
    // 처음 화면 안내에서는 내 설정에서 끈 기능의 설명도 뺀다(기능 안 안내는 그대로)
    visible: (key: string): boolean => {
      // 부서 공간 안내 줄: 나에게 보이는 부서 타일이 있을 때만
      if (key === 'dept') return deptTiles.length > 0;
      // 탭으로 옮긴 기능: 그 탭이 보이고 부모 기능 타일이 보일 때
      if (isSub(key)) {
        const par = parentOf(key);
        return subState(key).state !== 'hidden' && features.some((f) => f.key === par) && (!!role || myHidden.indexOf(par) < 0);
      }
      return features.some((f) => f.key === key) && (!!role || myHidden.indexOf(key) < 0);
    },
    // 전용 앱의 바로가기는 그 앱을 가리키므로 그 앱이 여는 기능만 링크를 만든다
    link: (key: string): string | undefined => (FEATURES.some((f) => f.key === key) && (!only || belongsTo(only, key)) ? featureLink(props.appLink, key) : undefined),
    color: (key: string): string | undefined => {
      const f = FEATURES.find((x) => x.key === key);
      return f && f.color;
    }
  };
  /** 학생 통합 자료가 있어야 하는 기능 */
  const needsRoster = role === 'upload' || role === 'homeroom' || role === 'lookup' || role === 'myclass' || role === 'volunteer';

  return (
    <ThemeProvider theme={props.isDarkTheme ? darkTheme : lightTheme} style={{ background: 'transparent' }}>
      <GuideContext.Provider value={guideCtx}>
      <div className={`${styles.app} ${props.isDarkTheme ? styles.dark : ''}`} data-rs-app="">
        <CloudSky night={props.isDarkTheme} className={styles.sky} />
        <header className={styles.banner}>
          {only ? (
            // 전용 앱: 처음 화면이 없으므로 누르는 단추가 아니라 이름표
            <div className={styles.brand} style={{ cursor: 'default' }}>
              <span className={styles.logo}>
                <img src={LOGO_URI} alt="" />
              </span>
              <span>
                <span className={styles.brandName}>{APP_NAME}</span>
                <span className={styles.brandSub}>
                  {SINGLE_APPS[only].icon} {feature ? feature.title : SINGLE_APPS[only].title}
                </span>
              </span>
            </div>
          ) : (
          <button type="button" className={styles.brand} onClick={() => goHome()} title="처음 화면으로">
            <span className={styles.logo}>
              <img src={LOGO_URI} alt="" />
            </span>
            <span>
              <span className={styles.brandName}>{APP_NAME}</span>
              <span className={styles.brandSub}>{feature ? `${feature.icon} ${feature.title}` : dept && !role ? `${dept.icon} ${dept.name}` : weeklyOpen && !role ? '📅 주간 업무 계획' : '선생님 업무를 조금 더 편하게'}</span>
            </span>
          </button>
          )}
          <nav className={styles.nav}>
            {feature && !only && backDept && backDeptName && (
              <button type="button" className={styles.navBtn} onClick={() => goDept(backDept)} title={`${backDeptName} 부서 공간으로`}>
                ← {backDeptName}
              </button>
            )}
            {(feature || (dept && !role) || (weeklyOpen && !role)) && !only && (
              <button type="button" className={styles.navBtn} onClick={() => goHome()} title="처음 화면으로">
                ← 처음 화면
              </button>
            )}
            {data && <AskHelperLink />}
            {data && <HelpToggle />}
            {only && props.onSignOut && (
              <button type="button" className={styles.navBtn} onClick={props.onSignOut} title="이 컴퓨터에서 로그아웃합니다(공용 컴퓨터)">
                🚪 <span className={styles.navText}>로그아웃</span>
              </button>
            )}
            {data && (
              <FeedbackButton
                graph={props.graph}
                config={props.config}
                data={data}
                appName={only ? `${SINGLE_APPS[only].app}(${APP_NAME})` : APP_NAME}
                feature={feature ? feature.title : only ? SINGLE_APPS[only].title : '처음 화면'}
              />
            )}
          </nav>
        </header>

        {error && (
          <div className={styles.emptyCard}>
            <div className={styles.emptyIcon}>🔌</div>
            <h3>앱을 준비하지 못했습니다</h3>
            <p>{error}</p>
            <div className={styles.emptyBtns}>
              <button type="button" className={styles.folderBtn} onClick={load}>
                🔄 다시 시도
              </button>
              {props.onSignOut && (
                <button type="button" className={styles.folderBtn} onClick={props.onSignOut}>
                  🚪 다른 계정으로 로그인
                </button>
              )}
            </div>
          </div>
        )}
        {!data && !error && <Spinner size={SpinnerSize.large} label="명단과 저장 위치를 불러오는 중..." />}
        {data && role && !feature && FEATURES.some((f) => f.key === role && tileState(f) === 'checking') && <Spinner size={SpinnerSize.large} label={ACCOUNTS_LOADING_MSG} />}

        {data && !role && dept && (
          <ViewBoundary key={`dept-${dept.id}`} onHome={() => choose(undefined)}>
            <DeptSpaceView
              graph={props.graph}
              data={data}
              dept={dept}
              admin={admin}
              features={ordered.filter((f) => f.key !== 'admin').map((f) => ({ key: f.key, icon: f.icon, title: f.title, desc: f.desc, color: f.color, mode: featureState(data.settings, f.key).mode }))}
              canOpen={canUse}
              onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
              onDirty={(d) => {
                deptDirty.current = d;
              }}
              onOpenFeature={(key) => {
                if (!canUse(key)) return;
                const from = dept.id;
                leaveTo(key as Role, () => setBackDept(from));
              }}
            />
          </ViewBoundary>
        )}
        {data && !role && !dept && weeklyOpen && (
          <ViewBoundary key="weekly" onHome={() => choose(undefined)}>
            <WeeklyPlanView
              graph={props.graph}
              data={data}
              config={props.config}
              admin={admin}
              appName={APP_NAME}
              appLink={props.appLink}
              initialWeek={weeklyWeek}
              onDirty={(d) => {
                weeklyDirty.current = d;
              }}
              saveRef={weeklySave}
              onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
            />
          </ViewBoundary>
        )}
        {data && !role && !dept && !weeklyOpen && deptOpen && school.status === 'loading' && <Spinner size={SpinnerSize.large} label={ACCOUNTS_LOADING_MSG} />}
        {data && !role && !dept && !weeklyOpen && !(deptOpen && school.status === 'loading') && (
          <ViewBoundary onHome={load}>
            <div className={styles.welcome}>
              <CloudBank className={styles.cloudBank} />
              <div className={styles.calf}>
                <CloudCalf sleep={props.isDarkTheme} />
              </div>
              <div className={styles.welcomeText}>
                <h2>안녕하세요, {shortName(data.me.displayName)} 선생님 👋</h2>
                <p className={styles.muted}>
                  무엇을 하시겠습니까?
                  {myCls.length > 0 && ` (${myCls.map((h) => `${h.grade}학년 ${h.cls}반`).join(', ')} 담임으로 확인되었습니다)`}
                </p>
              </div>
              <div className={styles.welcomeBtns}>
                <button
                  type="button"
                  className={`${styles.folderBtn} ${styles.cloudMain}`}
                  onClick={() => {
                    setDeptOpen(undefined);
                    setWeeklyOpen(true);
                  }}
                  title="이번 주 부서별 업무 계획을 봅니다. 부장·담당 선생님은 여기서 씁니다"
                >
                  📅 주간 업무 계획 확인 및 작성
                </button>
                <button type="button" className={styles.folderBtn} onClick={() => setMySettings(true)} title="처음 화면에 보일 기능, 오늘 한눈에 보일 칸, 아침 채팅을 정합니다(나에게만 적용)">
                  ⚙️ 내 설정
                </button>
              </div>
            </div>
            {data.rosterError && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                {data.rosterError} 보고서 올리기·확인하기·설문 모으기와 수업·분반 조회는 명단이 있어야 해서 잠시 쓸 수 없습니다. 채팅·당번·회람 등은 그대로 쓸 수 있습니다.{' '}
                <Link onClick={load}>다시 시도</Link>
              </MessageBar>
            )}
            {nameOnlyAdminMatch(props.config, data) && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                관리자 목록에 이름만 적혀 있어 관리 권한을 확인하지 못했습니다. 다른 관리자에게 이메일로 다시 지정해 달라고 해 주세요.
              </MessageBar>
            )}
            {homLines.length > 0 && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                {homLines.map((t) => (
                  <div key={t}>{t}</div>
                ))}
              </MessageBar>
            )}
            {linkNote && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setLinkNote(undefined)}>
                {linkNote}
              </MessageBar>
            )}
            {admin && settingsUnavailable() && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                (관리자에게만 보임) 학교 설정 파일이 손상됐거나 설정 폴더 링크를 열지 못해 기본 설정으로 열었습니다. 설정 저장은 막아 두었습니다. ⚙️ 관리 › 파일·연결에서 설정 폴더를 확인해 주세요.{' '}
                <Link onClick={load}>다시 시도</Link>
              </MessageBar>
            )}
            <RoleNoteBar me={data.me} />
            {!admin && settingsUnavailable() && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                학교 설정을 읽지 못해 기본 설정으로 열었습니다. 일부 기능이 평소와 다르게 보일 수 있습니다. 관리자에게 알려 주세요.{' '}
                <Link onClick={load}>다시 시도</Link>
              </MessageBar>
            )}
            {notice && (
              <MessageBar messageBarType={notice.tone === 'warning' ? MessageBarType.warning : MessageBarType.info} isMultiline>
                <span style={{ whiteSpace: 'pre-wrap', wordBreak: 'keep-all', overflowWrap: 'break-word' }}>📢 {notice.text}</span>
              </MessageBar>
            )}
            {/* 세특 부탁은 '오늘 한눈에'를 접거나 꺼도 보이게 따로(받았을 때만, 모두 쓰면 사라짐) */}
            <SetukAskBox graph={props.graph} data={data} myName={myName} />
            {(canUse('volunteer') || subState('volunteer').state === 'open') && (
              <VolunteerBox
                graph={props.graph}
                config={props.config}
                data={data}
                onClass={
                  canUse('myclass') && subState('volunteer').state === 'open'
                    ? () => {
                        choose('myclass');
                        setClassTab({ key: 'volunteer', n: Date.now() });
                      }
                    : undefined
                }
                onMine={
                  canUse('volunteer')
                    ? () => {
                        choose('volunteer');
                        setVolMine(true);
                      }
                    : undefined
                }
              />
            )}
            {(admin || m365Manager) && canUse('m365') && (
              <EnrollTodoBox
                graph={props.graph}
                data={data}
                enrollLink={fileLink(props.config, data.settings, 'enroll')}
                onOpen={() => {
                  choose('m365');
                  setM365Tab({ key: 'enroll', n: Date.now() });
                }}
              />
            )}
            <TodayCard
              graph={props.graph}
              config={props.config}
              data={data}
              myName={myName}
              showDuty={homeUse('duty')}
              canOpen={homeUse}
              hidden={todayHidden}
              onOpen={(key) => choose(key as Role)}
              forceOpen={linkFeature === 'today'}
              onHomonym={onCardHom}
            />
            {mySettings && (
              <Sheet title="⚙️ 내 설정" onClose={() => setMySettings(false)} width={560}>
                <p className={styles.muted} style={{ marginTop: 0 }}>
                  나에게만 적용됩니다. 고르면 바로 저장됩니다.
                </p>
                <h4 className={styles.mySetHead}>🧩 처음 화면에 보일 기능</h4>
                <div className={styles.todayPick}>
                  {myList.map((f) => (
                    <label key={f.key} className={styles.todayPickItem}>
                      <input type="checkbox" checked={myHidden.indexOf(f.key) < 0} onChange={() => toggleTile(f.key)} /> {f.icon} {f.title}
                    </label>
                  ))}
                </div>
                <p className={styles.muted} style={{ margin: '6px 0 0', fontSize: 13 }}>
                  순서는 처음 화면의 <b>↕ 순서 바꾸기</b>를 누른 뒤 타일을 끌어서 바꿉니다.
                  {myOrder.length > 0 && (
                    <>
                      {' '}지금은 내가 정한 순서입니다.{' '}
                      <Link onClick={() => saveMyOrder([])}>학교 기본 순서로</Link>
                    </>
                  )}
                </p>
                <h4 className={styles.mySetHead}>📋 오늘 한눈에 보일 칸</h4>
                <div className={styles.todayPick}>
                  {TODAY_BOXES.filter((b) => (b.k !== 'duty' || homeUse('duty')) && (b.k !== 'training' || homeUse('training'))).map((b) => (
                    <label key={b.k} className={styles.todayPickItem}>
                      <input type="checkbox" checked={todayHidden.indexOf(b.k) < 0} onChange={() => toggleBox(b.k)} /> {b.t}
                    </label>
                  ))}
                </div>
                <h4 className={styles.mySetHead}>💬 오늘 한눈에 아침 채팅</h4>
                <div>
                  <DigestButton graph={props.graph} config={props.config} data={data} myName={myName} showDuty={homeUse('duty')} link={featureLink(props.appLink, 'today')} />
                </div>
                {props.onSignOut && (
                  <>
                    <h4 className={styles.mySetHead}>🔐 로그인</h4>
                    <p className={styles.muted} style={{ margin: '0 0 6px' }}>
                      여러 선생님이 함께 쓰는 컴퓨터라면 다 쓴 뒤 로그아웃해 주세요. ({data.me.mail || data.me.userPrincipalName})
                    </p>
                    <button type="button" className={styles.folderBtn} onClick={props.onSignOut}>
                      🚪 이 컴퓨터에서 로그아웃
                    </button>
                  </>
                )}
                {/* 모든 선생님에게 보이는 앱 버전(8회차 더하기 C) */}
                <p className={styles.muted} style={{ margin: '18px 0 0', fontSize: 12, textAlign: 'right' }} data-rs-version="">
                  {appVersionLabel()}
                </p>
              </Sheet>
            )}
            {!features.some((f) => f.key !== 'admin' && myHidden.indexOf(f.key) < 0) && (
              <MessageBar messageBarType={MessageBarType.info} isMultiline>
                {features.some((f) => f.key !== 'admin')
                  ? '처음 화면에 보일 기능을 모두 껐습니다. ⚙️ 내 설정에서 다시 켤 수 있습니다.'
                  : '지금 쓸 수 있는 기능이 없습니다. 관리자가 기능을 다시 열면 여기에 보입니다.'}
              </MessageBar>
            )}
            <span className={styles.srOnly} role="status" aria-live="polite">
              {arrangeSay}
            </span>
            {dragTiles.length > 0 &&
              (arranging ? (
                <div className={styles.arrangeBar} data-arrange-bar="">
                  <span>
                    ↕ <span className={styles.arrangeLong}>타일을 </span>끌어서 옮기기 · <b>나에게만</b>
                    <span className={styles.arrangeKbd}> · 키보드: 타일로 이동한 뒤 화살표 키, Esc는 완료</span>
                    {deptTiles.length > 0 && <span> · 부서 타일은 기능 타일 뒤에 그대로 있습니다</span>}
                    {(settingsUnavailable() || !userCanSave() || userSaveFailed()) && <span className={styles.arrangeWarn}> · 지금은 설정을 저장할 수 없어 이 창에서만 유지됩니다</span>}
                  </span>
                  <span className={styles.arrangeBtns}>
                    {myOrder.length > 0 && (
                      <button type="button" className={`${styles.folderBtn} ${styles.arrangeLong}`} onClick={() => saveMyOrder([])}>
                        학교 기본 순서로
                      </button>
                    )}
                    {arrangeStartShown.current !== dragKeysRef.current && (
                      <button type="button" className={styles.folderBtn} onClick={() => { saveMyOrder(arrangeStart.current); setArranging(false); }}>
                        취소
                      </button>
                    )}
                    <button type="button" className={`${styles.folderBtn} ${styles.arrangeDone}`} onClick={() => setArranging(false)}>
                      ✓ 완료
                    </button>
                  </span>
                </div>
              ) : (
                <div className={styles.tileBar}>
                  {fixMsg && (
                    <span className={fixMsg.ok ? styles.fixOk : styles.fixBad} role="status">
                      {fixMsg.text}
                    </span>
                  )}
                  {userFileBroken() ? (
                    <span className={styles.arrangeWarn}>
                      {userSaveProblem()}{' '}
                      <button type="button" className={styles.linkBtn} disabled={fixBusy} aria-busy={fixBusy} onClick={() => fixUserFile().catch(() => undefined)}>
                        {fixBusy ? '고치는 중…' : '설정 파일 고치기'}
                      </button>
                    </span>
                  ) : (
                    (!userCanSave() || userSaveFailed()) && <span className={styles.arrangeWarn}>설정을 저장할 수 없어 이 창에서만 유지됩니다</span>
                  )}
                  <div className={styles.segment} role="group" aria-label="기능 타일 크기">
                    <button type="button" className={tileSize === 'large' ? styles.segOn : ''} aria-pressed={tileSize === 'large'} onClick={() => changeSize('large')}>
                      ▦ 설명까지
                    </button>
                    <button type="button" className={tileSize === 'small' ? styles.segOn : ''} aria-pressed={tileSize === 'small'} onClick={() => changeSize('small')}>
                      ☰ 이름만
                    </button>
                  </div>
                  <button ref={arrangeBtnRef} type="button" className={styles.folderBtn} onClick={() => setArranging(true)} disabled={dragTiles.length < 2} title={dragTiles.length < 2 ? '옮길 기능이 둘 이상일 때 쓸 수 있습니다' : '타일을 끌어서 내 순서를 정합니다(나에게만 적용)'}>
                    ↕ 순서 바꾸기
                  </button>
                </div>
              ))}
            <div className={`${styles.roleGrid} ${tileSize === 'small' ? styles.tilesSmall : ''} ${arranging ? styles.arranging : ''}`}>
              {arranging &&
                dragTiles.map((f, i) => (
                  <div key={f.key} ref={tileDs.rowRef('homeTiles', i)} className={`${styles.roleCard} ${tileState(f) !== 'open' ? styles.paused : ''} ${tileDs.rowClass('homeTiles', i)}`} style={tileState(f) === 'open' ? tileVars(f.color) : undefined}>
                    <div className={styles.icon} aria-hidden="true">
                      {f.icon}
                    </div>
                    <h2>{f.title}</h2>
                    {f.who.trim() && tileState(f) === 'open' && <WhoChip text={f.who} />}
                    {f.desc.trim() && tileState(f) === 'open' && (
                      <p>
                        <Rich text={joinParen(f.desc)} />
                      </p>
                    )}
                    {tileDs.handle('homeTiles', i, dragTiles.length, f.title, moveTile, {
                      grid: true,
                      className: styles.tileGrip,
                      children: <span className={styles.tileGripMark} aria-hidden="true" data-grip-index={i}>⠿</span>
                    })}
                  </div>
                ))}
              {arranging &&
                shownTiles
                  .filter((f) => f.key === 'admin')
                  .map((f) => (
                    <div key={f.key} className={`${styles.roleCard} ${styles.arrangeFixed}`} title="⚙️ 관리는 늘 맨 끝입니다">
                      <div className={styles.icon} aria-hidden="true">
                        {f.icon}
                      </div>
                      <h2>{f.title}</h2>
                      <div className={styles.who}>늘 맨 끝</div>
                    </div>
                  ))}
              {!arranging && gridTiles.map((f) => {
                if (tileState(f) === 'checking') {
                  return (
                    <div key={f.key} className={`${styles.roleCard} ${styles.paused} ${styles.checking}`} aria-disabled="true" aria-busy="true" title={ACCOUNTS_LOADING_MSG}>
                      <div className={styles.icon}>{f.icon}</div>
                      <h2>
                        {f.title}
                        <span className={styles.smallState}> · 확인 중</span>
                      </h2>
                      <div className={styles.who}>⏳ 담당자 확인 중</div>
                      <p>{ACCOUNTS_LOADING_MSG}</p>
                    </div>
                  );
                }
                if (tileState(f) === 'paused') {
                  const st = featureState(data.settings, f.key);
                  return (
                    <div key={f.key} className={`${styles.roleCard} ${styles.paused}`} aria-disabled={adminCanOpen(f.key) ? undefined : 'true'} title={`점검 중: ${st.note || '관리자가 잠시 이 기능을 멈췄습니다. 곧 다시 열립니다.'}`}>
                      <div className={styles.icon}>{f.icon}</div>
                      <h2>
                        {f.title}
                        <span className={styles.smallState}> · 점검 중</span>
                      </h2>
                      <div className={styles.who}>🔧 점검 중</div>
                      <p>{st.note || '관리자가 잠시 이 기능을 멈췄습니다. 곧 다시 열립니다.'}</p>
                      {adminCanOpen(f.key) && (
                        <button type="button" className={styles.adminOpen} onClick={() => choose(f.key)}>
                          🔒 관리자로 열기 →
                        </button>
                      )}
                    </div>
                  );
                }
                return (
                <button key={f.key} type="button" className={styles.roleCard} style={tileVars(f.color)} onClick={() => choose(f.key)}>
                  <div className={styles.icon} aria-hidden="true">
                    {f.icon}
                  </div>
                  <h2>{f.title}</h2>
                  {f.who.trim() && <WhoChip text={f.who} />}
                  {f.desc.trim() && (
                    <p>
                      <Rich text={joinParen(f.desc)} />
                    </p>
                  )}
                </button>
                );
              })}
              {!arranging && (
              <div className={`${styles.roleCard} ${styles.soon}`}>
                <div className={styles.icon}>🧩</div>
                <h2>새 기능 준비 중</h2>
                <p>
                  <b>다음 기능 업데이트</b>: {soon.next}
                </p>
                {soon.ask && <p>{soon.ask}</p>}
                <p className={styles.adminLine}>
                  👤 관리자: <b>{effectiveAdmins(props.config, data.settings).map((p) => `${p.name} 선생님`).join(', ')}</b>
                  <br />
                  <span className={styles.muted}>오류나 바라는 점은 오른쪽 위 📮 버튼으로 보내 주세요.</span>
                </p>
              </div>
              )}
            </div>
            {tileSize === 'small' && !arranging && (
              <p className={`${styles.muted} ${styles.smallSoon}`}>
                <span>🧩 다음 기능 업데이트: {soon.next}</span>
                <span>👤 관리자: {effectiveAdmins(props.config, data.settings).map((p) => `${p.name} 선생님`).join(', ')}</span>
                <span>오류나 바라는 점은 오른쪽 위 📮 버튼으로</span>
              </p>
            )}
            <div style={{ marginTop: 16 }}>
              <Guide id="home" />
            </div>
          </ViewBoundary>
        )}

        {data && feature && needsRoster && data.rosterError ? (
          <div className={styles.emptyCard}>
            <div className={styles.emptyIcon}>📋</div>
            <h3>명단을 읽지 못해 이 기능을 열 수 없습니다</h3>
            <p>{data.rosterError}</p>
            <p className={styles.muted}>학생 통합 자료가 다른 곳으로 옮겨졌거나 이름이 바뀌었으면 관리자가 ⚙️ 관리 › 파일·연결에서 다시 이어 주세요.</p>
            <div className={styles.emptyBtns}>
              <button type="button" className={styles.folderBtn} onClick={load}>
                🔄 다시 시도
              </button>
              <button type="button" className={styles.folderBtn} onClick={() => choose(undefined)}>
                ← 처음 화면
              </button>
            </div>
          </div>
        ) : (
          <ViewBoundary key={role || 'home'} onHome={only ? undefined : () => choose(undefined)}>
        <SchoolAccountsContext.Provider value={school}>
        {/* 전용 앱: 처음 화면이 없으니 안내를 기능 화면 위(못 열면 안내 카드)에 보인다 */}
        {only && data && linkNote && feature && (
          <MessageBar messageBarType={MessageBarType.info} isMultiline onDismiss={() => setLinkNote(undefined)}>
            {linkNote}
          </MessageBar>
        )}
        {/* 처음 화면에만 있던 학교 설정 경고·공지를 전용 앱에서는 기능 위에 */}
        {only && data && settingsUnavailable() && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            {admin
              ? '(관리자에게만 보임) 학교 설정 파일이 손상됐거나 설정 폴더 링크를 열지 못해 기본 설정으로 열었습니다. 설정 저장은 막아 두었습니다. 대진고 편의 기능 앱의 ⚙️ 관리 › 파일·연결에서 설정 폴더를 확인해 주세요.'
              : '학교 설정을 읽지 못해 기본 설정으로 열었습니다. 일부 기능이 평소와 다르게 보일 수 있습니다. 관리자에게 알려 주세요.'}{' '}
            {/* 다시 불러오기는 쓰던 채팅 내용을 지우므로 여기서는 안내만(앱을 다시 열면 다시 읽음) */}
            나중에 앱을 다시 열면 다시 읽습니다.
          </MessageBar>
        )}
        {only && data && feature && notice && (
          <MessageBar messageBarType={notice.tone === 'warning' ? MessageBarType.warning : MessageBarType.info} isMultiline>
            <span style={{ whiteSpace: 'pre-wrap', wordBreak: 'keep-all', overflowWrap: 'break-word' }}>📢 {notice.text}</span>
          </MessageBar>
        )}
        {only && data && feature && admin && featureState(data.settings, only).mode !== 'all' && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            (관리자에게만 보임) 이 기능은 지금 모든 선생님께 열려 있지 않습니다. 관리자라서 열렸습니다. 켜기·끄기는 대진고 편의 기능 앱의 ⚙️ 관리 › 기능 켜기·끄기에서 바꿉니다.
          </MessageBar>
        )}
        {only && data && !feature && !FEATURES.some((f) => f.key === role && tileState(f) === 'checking') && (
          <div className={styles.emptyCard}>
            <div className={styles.emptyIcon}>⏸️</div>
            <h3>지금은 ‘{SINGLE_APPS[only].title}’를 열 수 없습니다</h3>
            <p>{linkNote || '관리자가 이 기능을 잠시 막아 두었거나 아직 준비 중일 수 있습니다.'}</p>
            <p className={styles.muted}>다른 기능은 Teams의 ‘{APP_NAME}’ 앱에서 쓰세요. 계속 안 되면 관리자에게 알려 주세요.</p>
            <div className={styles.emptyBtns}>
              <button type="button" className={styles.folderBtn} onClick={load}>
                🔄 다시 시도
              </button>
            </div>
          </div>
        )}
        {data && feature && role === 'admin' && (
          <AdminView
            data={data}
            graph={props.graph}
            config={props.config}
            appName={APP_NAME}
            appLink={props.appLink}
            features={ordered.filter((f) => f.key !== 'admin').map((f) => ({ key: f.key, icon: f.icon, title: f.title, who: f.who, desc: f.desc, color: f.color, managed: f.key === 'classChange' || f.key === 'duty' || f.key === 'training' || f.key === 'm365' || f.key === 'ttMake' || f.key === 'classAssign', noAll: FEATURE_NO_ALL.indexOf(f.key) >= 0 }))}
            subFeatures={FEATURES.filter((f) => isSub(f.key)).map((f) => ({ key: f.key, icon: f.icon, title: f.title, parent: FEATURE_TITLES[parentOf(f.key)], parentKey: parentOf(f.key), stateKey: subStateKey(f.key) }))}
            tileDefaults={TILE_DEFAULTS}
            nameDefaults={FEATURE_TITLES}
            defaultOrder={FEATURES.filter((f) => f.key !== 'admin' && !isSub(f.key) && !notYetLive(f.key)).map((f) => f.key)}
            onOpen={(key) => (adminCanOpen(key) || (isSub(key) && subState(key).state === 'open')) && leaveTo(key as Role)}
            canOpen={canUse}
            onOpenFeature={(key) => (isSub(key) ? subState(key).state === 'open' : canUse(key)) && leaveTo(key as Role)}
            onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
            onOpenDept={(id) => leaveTo(`dept:${id}` as Role)}
          />
        )}
        {data && feature && role === 'upload' && (
          <UploadView
            data={data}
            graph={props.graph}
            config={props.config}
            appLink={props.appLink}
            appName={APP_NAME}
            survey={subState('survey')}
            openTab={subTab && subTab.key === 'survey' ? subTab : undefined}
            teamsWork={subState('teamsWork')}
            openWork={subTab && subTab.key === 'teamsWork' ? subTab : undefined}
          />
        )}
        {data && feature && role === 'volunteer' && <VolunteerView data={data} graph={props.graph} config={props.config} appLink={props.appLink} mine={volMine} />}
        {data && feature && role === 'homeroom' && <HomeroomView data={data} graph={props.graph} config={props.config} />}
        {viewData && feature && role === 'lookup' && <LookupView data={viewData} graph={props.graph} config={props.config} />}
        {data && feature && role === 'myclass' && (
          <MyClassView data={data} graph={props.graph} config={props.config} appName={APP_NAME} appLink={props.appLink} openArg={linkFeature === 'myclass' ? linkArg || undefined : undefined} reports={subState('homeroom')} openTab={subTab && subTab.key === 'homeroom' ? subTab : undefined} volunteer={subState('volunteer')} openVolunteer={classTab} />
        )}
        {data && feature && role === 'chat' && (
          <SendChatView
            data={data}
            graph={props.graph}
            config={props.config}
            appLink={props.appLink}
            openPoll={linkFeature === 'chat' ? pollIdFromArg(linkArg) : undefined}
            appName={APP_NAME}
            circular={subState('circular')}
            openTab={subTab && subTab.key === 'circular' ? subTab : undefined}
            openCircular={linkFeature === 'circular' ? linkArg || undefined : undefined}
          />
        )}
        {data && feature && role === 'classChange' && (
          <ClassChangeView
            data={data}
            graph={props.graph}
            config={props.config}
            appName={APP_NAME}
            appLink={props.appLink}
            onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
          />
        )}
        {data && feature && role === 'enrollment' && (
          <EnrollmentView
            data={data}
            graph={props.graph}
            config={props.config}
            appName={APP_NAME}
            appLink={props.appLink}
            onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
          />
        )}
        {viewData && feature && role === 'schedule' && <ScheduleView data={viewData} graph={props.graph} config={props.config} />}
        {data && feature && role === 'training' && (
          <TrainingView
            data={data}
            graph={props.graph}
            config={props.config}
            appName={APP_NAME}
            appLink={props.appLink}
            openId={linkFeature === 'training' ? linkArg || undefined : undefined}
            onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
          />
        )}
        {data && feature && role === 'm365' && <M365CenterView
            data={data}
            graph={props.graph}
            manager={m365Manager && !admin}
            enrollLink={fileLink(props.config, data.settings, 'enroll')}
            openTab={m365Tab}
            allowed={effectiveAdmins(props.config, data.settings)
              .concat(m365Managers(data.settings))
              .map((x) => x.email || '')
              .filter((x) => !!x)}
          />}
        {data && feature && role === 'ttMake' && (
          <React.Suspense fallback={<Spinner size={SpinnerSize.large} label="시간표 짜기를 여는 중..." />}>
            <TtMakeView data={data} graph={props.graph} config={props.config} dark={props.isDarkTheme} />
          </React.Suspense>
        )}
        {data && feature && role === 'classAssign' && (
          <React.Suspense fallback={<Spinner size={SpinnerSize.large} label="반 배정을 여는 중..." />}>
            <ClassAssignView data={data} graph={props.graph} config={props.config} dark={props.isDarkTheme} />
          </React.Suspense>
        )}
        {data && feature && role === 'rooms' && (
          <RoomsView data={data} graph={props.graph} config={props.config} appName={APP_NAME} appLink={props.appLink} onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))} />
        )}
        {data && feature && role === 'duty' && (
          <DutyView
            data={data}
            graph={props.graph}
            config={props.config}
            appName={APP_NAME}
            appLink={props.appLink}
            onSettings={(settings) => setData((d) => (d ? { ...d, settings } : d))}
          />
        )}
        </SchoolAccountsContext.Provider>
          </ViewBoundary>
        )}
      </div>
      {leaveConfirmEl}
      {fixConfirmEl}
      {saveLeaveConfirmEl}
      </GuideContext.Provider>
    </ThemeProvider>
  );
}
