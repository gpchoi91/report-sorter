import * as React from 'react';
import { audit } from '../services/audit';
import { Checkbox, DefaultButton, Dialog, DialogFooter, DialogType, Dropdown, IComboBoxOption, IDropdownOption, Link, MessageBar, MessageBarType, PrimaryButton, ProgressIndicator, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import { DetailText } from './ViewBoundary';
import { hasKorean, withDetail } from '../services/errorDetail';
import styles from './ReportSorter.module.scss';
import { AppComboBox } from './Combo';
import { IAppData, IAppConfig, myClasses } from '../services/config';
import { appHomonyms, homonymLinks, permissionWho } from '../services/names';
import { homeroomNotes } from '../services/access';
import { useSchoolAccounts } from './useSchoolAccounts';
import { Graph, friendlyError } from '../services/graph';
import { maybeAskText } from '../services/limits';
import { IHomeroom, IStudent, IStudentRef, classKey, currentSchoolYear, isUsableName, maskStudents, sanitizeName, shortName, toStudentId } from '../services/classify';
import {
  IClassResult,
  IPlan,
  IPlanItem,
  buildChatHtml,
  backupOriginals,
  buildPlan,
  IActivityMeta,
  moveItemToClass,
  notifyTeachers,
  nowStamp,
  RECORD_AREAS,
  resplitExcel,
  recordMissing,
  runPlan
} from '../services/processor';
import { cancelNotSubmitted, listActivityNames } from '../services/activities';
import { isYearBoundary, rosterMismatches } from '../services/classFolder';
import { userGet, userSet } from '../services/store';
import { IUploadHistory, addHistory, clearHistory, loadHistory, normalizeName, removeHistory, similarNames } from '../services/history';
import { Steps } from './Steps';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab, useTabName } from './Guide';
import { SurveyView } from './SurveyView';
import { ISubOpen, ISubState, SubAdminNote, SubPaused } from './SubFeature';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { useStay } from './useStay';
import { filesFromDrop, filesFromInput, pathOf } from './folderPick';
import { featureLink } from '../services/enrollment';
import { effectiveMissing, refFromId } from '../services/participants';
import { MissingPanel } from './MissingPanel';
import { ExternalFluentLink } from './ExternalLink';
import { IWorkPicked, WorkPick, WorkSource, WorkSummary } from './TeamsWork';
import type { IWorkRecord } from '../services/teamsWork';
import { WorkHistory, workRecord } from './TeamsWorkHistory';
import { WORK_NAME, WORK_SCOPES } from '../services/teamsWorkPerm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appLink?: string;
  /** 앱 이름(설문 결과 채팅에 씀) */
  appName?: string;
  /** 설문 결과 모으기 탭 상태(관리 › 기능 켜기·끄기의 '설문 결과 모으기') */
  survey?: ISubState;
  /** 처음 열 탭(예전 설문 결과 모으기 바로가기·관리 화면에서 열 때) */
  openTab?: ISubOpen;
  /** '팀즈 과제에서 가져오기' 상태(관리 › 기능 켜기·끄기). 없으면 숨김 */
  teamsWork?: ISubState;
  /** 관리 화면 '열기 →'로 바로 팀즈 과제 고르기부터 열 때 */
  openWork?: ISubOpen;
}

type UpTab = 'upload' | 'history' | 'survey';

const ACCEPT = '.hwp,.hwpx,.xlsx,.xls,.xlsm,.zip,.pdf,.doc,.docx,.ppt,.pptx,.jpg,.jpeg,.png,.txt';
const UNASSIGNED = '-';
const STEPS = ['활동 정보', '파일 선택', '분류 확인', '완료'];
const WORK_STEPS = ['가져올 곳', '과제 고르기', '확인하고 보내기', '완료'];
/** 활동 묶음마다 다른 색 */
const ACT_COLORS = ['#5b5fc7', '#0f9d58', '#e8710a', '#c239b3', '#0078d4', '#b4009e'];

function studentText(s: IStudent | IStudentRef): string {
  const n = (s as IStudent).name;
  return n ? `${toStudentId(s)} ${n}` : toStudentId(s);
}

/** 반·학생을 무엇으로 찾았는지(뜻이 분명한 말로, 2회차 D 중간1) */
const reasonText: Record<IPlanItem['reason'], string> = {
  id: '학번으로 찾음',
  name: '이름으로 찾음(학번 없음)',
  class: '반 표기로 찾음(학생 모름)',
  excel: '엑셀 줄마다 나눔',
  none: '반을 못 찾음',
  ambiguous: '여러 반이 함께 적혀 있음',
  'name-weak': '짧은 이름으로만 찾음(학번 없음)',
  'id-unknown': '명단에 없는 학번',
  'id-dup': '명단에 같은 학번 학생이 둘',
  conflict: '학번과 이름이 서로 다른 학생',
  account: '제출한 계정으로 찾음'
};

/** 확인이 필요한 근거의 자세한 설명(짧은 표시의 '▸ 자세히'를 누르면 펼쳐 보인다) */
const reasonHelp: Partial<Record<IPlanItem['reason'], string>> = {
  'name-weak': '파일 이름에 학번이 없고 2글자 이름이나 짧은 영문 정식 이름(7글자 미만)으로만 찾았습니다. 흔한 낱말일 수도 있으니 학생이 맞는지 확인해 주세요.',
  'id-unknown': '학번은 읽었지만 학생 명단에 없습니다. 전학생이거나 학번을 잘못 쓴 것인지 확인해 주세요.',
  'id-dup': '학생 명단에 같은 학번이 둘 있습니다. 학생 이름을 확인해 주세요.'
};

/** 저장은 되지만 한 번 확인이 필요한 근거(노란 글씨) */
const CHECK_REASONS: IPlanItem['reason'][] = ['name-weak', 'id-unknown', 'id-dup'];

/** 미리보기·저장에 다 합쳐 이만큼 넘으면 나눠 올리도록 알린다 */
const BIG_TOTAL = 300 * 1024 * 1024;

function fmtWhen(iso: string): string {
  const d = new Date(iso);
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getMonth() + 1}/${d.getDate()} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

type LogLine = { t: string; l: string };

interface IActBlock extends IActivityMeta {
  id: number;
  name: string;
  files: File[];
  plan?: IPlan;
  /** 활동은 했지만 보고서를 내지 않은 학생(학번) */
  missing?: string[];
  /** 팀즈 과제에서 가져온 묶음(files는 비어 있고 plan에 제출 파일이 들어 있음) */
  work?: IWorkPicked;
  /** '같은 활동으로 더 올리기'로 남긴 이름·설명(그대로면 새로 적은 것이 아님) */
  kept?: string;
}

interface IActResult {
  activity: string;
  color: string;
  results: IClassResult[];
  backup?: { saved: number; folderUrl?: string; errors: string[] };
  meta?: IActivityMeta;
  work?: IWorkPicked;
}

let blockSeq = 0;
const newBlock = (name = ''): IActBlock => ({ id: ++blockSeq, name, files: [] });
/** 팀즈 과제 제목으로 정한 처음 활동명 */
const workName = (w: IWorkPicked): string => (w.assignment.title === '(제목 없음)' ? '' : w.assignment.title);
const textSig = (b: IActivityMeta & { name: string }): string => JSON.stringify([b.name.trim(), (b.description || '').trim(), b.areas || [], (b.remark || '').trim()]);
/** 손으로 넣거나 고친 것이 있는 묶음(비우기 전에 묻는다). 팀즈 과제는 고르기만 한 것이면 다시 고르면 되므로 묻지 않는다 */
const blockTouched = (b: IActBlock): boolean =>
  textSig(b) !== (b.kept || textSig({ name: b.work ? workName(b.work) : '' })) ||
  (b.work ? b.plan !== b.work.result.plan || b.missing !== b.work.result.missing : b.files.length > 0 || !!b.plan);

/** 같은 파일을 두 번 넣었을 때 안내(R2U-17: 앱이 알아서 한 번만 넣음 → 오류가 아니라 안내) */
export function dupFilesNotice(paths: string[]): string {
  return `이미 넣은 파일과 같은 파일 ${paths.length}개는 한 번만 넣었습니다: ${paths.slice(0, 3).join(', ')}${paths.length > 3 ? ' 등' : ''}`;
}

/** 끌어 놓기에서 읽지 못한 파일·폴더를 빼고 넣었을 때 안내(R2U-17) */
export function dropSkippedNotice(failed: string[]): string {
  return `읽지 못한 파일·폴더 ${failed.length}개는 빼고 넣었습니다: ${failed.slice(0, 3).join(', ')}${failed.length > 3 ? ' 등' : ''}. 빠진 것은 '파일 고르기'로 다시 넣어 주세요.`;
}

/** 한 번 연 올리기 화면은 탭을 오가도 결과가 남는다. 설문 결과·올린 기록에서 저장하거나 보내는 중이면 끝날 때까지 기다린다 */
const UP_KEEPS = ['upload'];

export function UploadView(props: IProps): React.ReactElement {
  const user = props.data.me.mail || props.data.me.userPrincipalName || props.data.me.id;
  const sv: ISubState = props.survey || { state: 'hidden' };
  const show = { survey: sv.state !== 'hidden' };
  const svName = useTabName('upload', 'survey');
  const first = useFirstTab('upload', show) as UpTab;
  const [tab, setTab] = React.useState<UpTab>(props.openTab && show.survey ? 'survey' : first);
  React.useEffect(() => {
    if (props.openTab && show.survey) setTab('survey');
  }, [props.openTab && props.openTab.n]);
  // 설문 탭이 숨겨지면(설정 바뀜) 첫 탭으로
  React.useEffect(() => {
    if (tab === 'survey' && !show.survey) setTab(first);
  }, [show.survey]);
  /** 한 번 연 올리기 화면은 탭을 옮겨도 그대로 둔다(저장하는 중·결과 화면이 사라지지 않게) */
  const [seen, setSeen] = React.useState(tab === 'upload');
  React.useEffect(() => {
    if (tab === 'upload') setSeen(true);
  }, [tab]);
  const [history, setHistory] = React.useState<IUploadHistory[]>(() => loadHistory(user));
  const [confirm, confirmEl] = useConfirm();
  const [stay, stayEl] = useStay(UP_KEEPS);

  return (
    <>
      <FeatureTitle feature="upload" icon="📤" name="보고서 올리기" />
      <FeatureIntro feature="upload" />
      <FeaturePivot
        feature="upload"
        selected={tab}
        onSelect={(k) => setTab(k as UpTab)}
        keeps={UP_KEEPS}
        show={show}
        icons={{ upload: 'CloudUpload', history: 'History', survey: 'BarChartVertical' }}
        suffix={{ history: ` (${history.length})` }}
      />
      <div style={{ marginTop: 12 }}>
        {(seen || tab === 'upload') && (
          <div hidden={tab !== 'upload'}>
            <UploadFlow {...props} history={history} onSaved={(year, act, r, work, meta) => setHistory(addHistory(user, year, act, r, work, meta))} />
          </div>
        )}
        {tab === 'survey' && show.survey ? (
          sv.state === 'paused' ? (
            <SubPaused name={svName} note={sv.note} />
          ) : (
            <>
              {sv.adminView && <SubAdminNote name={svName} view={sv.adminView} />}
              <SurveyView data={props.data} graph={props.graph} config={props.config} appName={props.appName || ''} appLink={props.appLink} embedded />
            </>
          )
        ) : tab === 'upload' ? null : (
          <HistoryList
            list={history}
            renderWork={props.teamsWork && props.teamsWork.state === 'open' ? (h) => <WorkHistory {...props} entry={h} onDone={setHistory} user={user} /> : undefined}
            onClear={() => stay(async () => {
              if (!(await confirm('올리기 기록을 모두 지웁니다.\n• SharePoint에 저장된 파일은 그대로 남습니다.', '기록 모두 지우기'))) return;
              clearHistory(user);
              setHistory([]);
            })}
            onRemove={(h) => stay(() => setHistory(removeHistory(user, h.at, h.activity)))}
          />
        )}
      </div>
      {confirmEl}
      {stayEl}
    </>
  );
}

// ======================= 올리기 흐름 =======================

function UploadFlow({
  data,
  graph,
  config,
  appLink,
  appName,
  teamsWork,
  openWork,
  history,
  onSaved
}: IProps & { history: IUploadHistory[]; onSaved: (year: number, activity: string, r: IClassResult[], work?: IWorkRecord, meta?: IActivityMeta) => void }): React.ReactElement {
  const thisYear = currentSchoolYear();
  const [year, setYear] = React.useState<number>(thisYear);
  // 두 반 담임이면 두 반 모두 '내 반'(담임 알림 미리보기에서 '보내지 않음')
  // 권한(내 반)이라 엄격하게: 연결표까지 보고 누구인지 모르면 이름 줄은 내 반이 아님
  // 학교 계정 목록은 처음 화면이 읽은 것과 같은 것(C1: 한 분만 괄호로 적힌 담임 줄이 다른 김영수의 '내 반'이 되어 진짜 담임 알림이 빠지지 않게)
  const school = useSchoolAccounts();
  const judge = React.useMemo(() => {
    const who = permissionWho(data, school ? { school } : {});
    const cls = myClasses(data.homerooms, data.me, undefined, who);
    // 계정 목록을 읽는 동안 판정을 미룬 이메일 없는 담임 줄(미리보기에 '확인 중', 4회차 I7)
    return { mine: cls, pending: homeroomNotes(data.homerooms, who, cls).pending };
  }, [data, school]);
  const mine = judge.mine;
  /** 실제 보내기도 미리보기와 같은 규칙(I4): 내 반은 'self', 이메일 없는 담임 줄은 같은 이름 규칙·연결표로 */
  const notifyKnown = { myClasses: mine, homonyms: appHomonyms(data), links: homonymLinks(data.settings) };
  /** 고른 학년도 폴더의 반 폴더 이름(활동명 자동완성 조회에서 함께 받음) */
  const [yearFolders, setYearFolders] = React.useState<string[] | undefined>();
  // 3회차 C4: 1~2월에 지난(지금) 학년도 폴더의 담임이 명단 담임과 다르면 명단이 새 학년도로 바뀌었을 수 있다
  const mismatch = React.useMemo(
    () => (yearFolders && year === thisYear && isYearBoundary() ? rosterMismatches(yearFolders, data.homerooms) : []),
    [yearFolders, year, thisYear, data.homerooms]
  );
  const [blocks, setBlocks] = React.useState<IActBlock[]>(() => [newBlock()]);
  const [known, setKnown] = React.useState<string[]>([]);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [notify, setNotify] = React.useState(true);
  const [note, setNote] = React.useState('');
  const [log, setLog] = React.useState<LogLine[]>([]);
  const [results, setResults] = React.useState<IActResult[] | undefined>();
  const [error, setError] = React.useState<string | undefined>();
  /** 앱이 알아서 정리했다는 안내(같은 파일 한 번만 넣음·못 읽은 폴더 뺌): 오류가 아니라 노란 막대(R2U-17) */
  const [notice, setNotice] = React.useState<string | undefined>();
  const [selected, setSelected] = React.useState<Set<string>>(new Set());
  const [bulkTarget, setBulkTarget] = React.useState<string | undefined>();
  const [confirm, confirmEl] = useConfirm();
  /** 취소하는 동작의 확인창: 닫는 단추를 '닫기'로(useConfirm의 cancelText 옵션) */
  const askWith = confirm as (message: string, okText?: string, opts?: { cancelText?: string }) => Promise<boolean>;
  /** 보고서를 가져올 곳: 내 컴퓨터 파일(지금 방식) / 팀즈 과제(켜져 있을 때만 고를 수 있음) */
  const workOn = !!teamsWork && teamsWork.state === 'open';
  const [source, setSource] = React.useState<'pc' | 'teams'>(workOn && openWork ? 'teams' : 'pc');
  /** 팀즈 과제를 누른 때 바로 받기 시작한 권한 */
  const [workAsked, setWorkAsked] = React.useState<Promise<void> | undefined>();
  const byTeams = workOn && source === 'teams';
  /** 퀴즈로 답한 과제: 답이 모인 엑셀을 골라 '설문 결과 모으기'와 같은 방법으로 보낸다 */
  const [quiz, setQuiz] = React.useState<IWorkPicked | undefined>();
  const [quizBusy, setQuizBusy] = React.useState(false);

  // 저장하는 동안 창을 닫으려 하면 한 번 묻는다(파일만 저장되고 담임 알림이 안 가는 일을 막음)
  // 저장하기 전에 넣은 활동·파일이 있으면 처음 화면으로 갈 때 묻는다(R3I-1. 탭은 옮겨도 남아 묻지 않음)
  const entered = blocks.some(blockTouched) || !!note.trim();
  useLeaveGuard(!!progress || !!busy || quizBusy ? 'busy' : !results && entered && 'dirty', 'upload', '넣은 활동과 파일을 아직 저장하지 않았습니다. 나가면 모두 비워집니다. 그래도 나갈까요?');
  // 결과 화면에서 알림·미제출 표시를 보내는 중이면 새로 올리기로 비우지 않는다
  const [stay, stayEl] = useStay();

  // 활동명 자동완성: 그 학년도에 이미 있는 활동 폴더 이름
  React.useEffect(() => {
    let alive = true;
    setYearFolders(undefined);
    listActivityNames(graph, data.driveId, config.rootFolder, year, (names) => alive && setYearFolders(names))
      .then((n) => alive && setKnown(n))
      .catch(() => alive && setKnown([]));
    return () => {
      alive = false;
    };
  }, [graph, data.driveId, config.rootFolder, year]);

  const classOptions: IDropdownOption[] = React.useMemo(
    () => [
      { key: UNASSIGNED, text: '반 미지정 (저장 안 함)' },
      ...data.homerooms.map((h) => ({
        key: classKey(h.grade, h.cls),
        text: `${h.grade}학년 ${h.cls}반 (${h.teacherName})`
      }))
    ],
    [data.homerooms]
  );

  const update = (id: number, fn: (b: IActBlock) => IActBlock): void =>
    setBlocks((prev) => prev.map((b) => (b.id === id ? fn(b) : b)));

  // 파일이 있거나, 파일 없이 이름만 있는 활동(미제출 학생만 기록)
  const filled = blocks.filter((b) => b.files.length > 0 || b.name.trim());
  const missingOf = (b: IActBlock): string[] => (b.plan ? effectiveMissing(b.missing || [], submittedIds(b.plan.items)) : []);
  const anyMissing = filled.some((b) => missingOf(b).length > 0);
  const planned = filled.length > 0 && filled.every((b) => b.plan);
  const allItems = filled.reduce<IPlanItem[]>((a, b) => a.concat(b.plan ? b.plan.items : []), []);
  const badNames = filled.filter((b) => b.name.trim() && !isUsableName(b.name)).map((b) => b.name.trim());
  const namesOk = filled.length > 0 && filled.every((b) => b.name.trim()) && !badNames.length;
  const totalSize = filled.reduce((n, b) => n + b.files.reduce((m, f) => m + (f.size || 0), 0), 0);
  // 폴더 이름이 같아지는 활동('독서/토론'과 '독서 토론')도 같은 활동으로 본다
  const nameKey = (n: string): string => normalizeName(sanitizeName(n) || n);
  const dupNames = (() => {
    const seen = new Map<string, number>();
    blocks.forEach((b) => b.name.trim() && seen.set(nameKey(b.name), (seen.get(nameKey(b.name)) || 0) + 1));
    return Array.from(seen.values()).some((n) => n > 1);
  })();
  const step = results ? 3 : byTeams ? (planned || quiz ? 2 : 1) : planned ? 2 : blocks.some((b) => b.name.trim()) ? 1 : 0;
  const running = !!progress;

  const addFiles = (id: number, list: File[]): void => {
    if (!list.length) return;
    // 같은 경로·크기·고친 때면 같은 파일로 본다(U-9: 다른 폴더의 같은 이름·크기 파일이 말없이 빠지지 않게). 뺀 것은 알린다
    const key = (f: File): string => `${pathOf(f)}|${f.size}|${f.lastModified || 0}`;
    const cur = blocks.find((b) => b.id === id);
    const had = new Set((cur ? cur.files : []).map(key));
    const dups = list.filter((f, i) => had.has(key(f)) || list.findIndex((g) => key(g) === key(f)) !== i);
    if (dups.length) setNotice(dupFilesNotice(dups.map(pathOf)));
    update(id, (b) => {
      const seen = new Set(b.files.map(key));
      const add = list.filter((f) => {
        if (seen.has(key(f))) return false;
        seen.add(key(f));
        return true;
      });
      return { ...b, files: [...b.files, ...add], plan: undefined };
    });
  };

  const analyze = async (): Promise<void> => {
    setError(undefined);
    setSelected(new Set());
    try {
      const next: IActBlock[] = [];
      for (const b of blocks) {
        if (!b.files.length) {
          // 파일 없는 활동: 미제출 학생만 적을 수 있게 빈 분류 결과
          next.push(b.name.trim() ? { ...b, plan: { items: [], excels: [] } } : b);
          continue;
        }
        setBusy(`${b.name.trim() || '활동'}: 파일을 살펴보는 중...`);
        next.push({ ...b, plan: await buildPlan(b.files, data.students, (s) => setBusy(`${b.name.trim() || '활동'}: ${s}`)) });
      }
      setBlocks(next);
    } catch (e) {
      setError(friendlyError(e));
    } finally {
      setBusy(undefined);
    }
  };

  /** 어느 활동 묶음에 있든 id로 찾아 반을 바꾼다 */
  const moveItems = (ids: string[], key: string): void => {
    const set = new Set(ids);
    setBlocks((prev) =>
      prev.map((b) =>
        b.plan && b.plan.items.some((i) => set.has(i.id))
          ? {
              ...b,
              plan: {
                ...b.plan,
                items: b.plan.items.map((i) => {
                  if (!set.has(i.id)) return i;
                  // 학생도 새 반 명단으로 다시 맞춘다(원래 반 학생이 새 반 기록·담임 채팅에 들어가지 않게, U-1)
                  if (key === UNASSIGNED) return moveItemToClass(i, undefined, data.students);
                  const [g, c] = key.split('-').map(Number);
                  return moveItemToClass(i, { grade: g, cls: c }, data.students);
                })
              }
            }
          : b
      )
    );
  };

  const toggle = (id: string, on: boolean): void => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (on) next.add(id);
      else next.delete(id);
      return next;
    });
  };

  const removeItem = (id: string): void => {
    setBlocks((prev) =>
      prev.map((b) => (b.plan ? { ...b, plan: { ...b.plan, items: b.plan.items.filter((i) => i.id !== id) } } : b))
    );
    toggle(id, false);
  };

  const chooseColumn = async (blockId: number, excelKey: string, sheet: string, col: number): Promise<void> => {
    const b = blocks.find((x) => x.id === blockId);
    if (!b || !b.plan) return;
    setBusy('엑셀을 다시 나누는 중...');
    try {
      const plan = await resplitExcel(b.plan, excelKey, sheet, col, data.students);
      update(blockId, (x) => ({ ...x, plan }));
    } catch (e) {
      console.warn('엑셀 다시 나누기 실패', e);
      setError('고른 열로 반별로 나누지 못했습니다. 다른 열을 골라 보거나, 한 반 파일이면 반을 확인해 주세요.');
    } finally {
      setBusy(undefined);
    }
  };

  /** 활동 묶음마다 원본 백업 폴더 일시(다시 시도해도 같은 폴더) */
  const backupStamps = React.useRef(new Map<number, string>());

  const run = async (): Promise<void> => {
    const todo = filled.filter((b) => b.plan);
    const ready = todo
      .map((b) => ({
        b,
        items: b.plan!.items.filter((i) => i.grade && i.cls),
        missing: missingOf(b)
          .map((id) => data.students.find((s) => toStudentId(s) === id) || refFromId(id))
          .filter((s): s is IStudent | IStudentRef => !!s)
      }))
      .filter((r) => r.items.length || r.missing.length);
    const total = ready.reduce((n, r) => n + r.items.length + r.b.files.length, 0);
    const skipped = allItems.filter((i) => !i.grade || !i.cls).length;
    const noHr = allItems.filter((i) => i.grade && i.cls && !data.homerooms.some((h) => h.grade === i.grade && h.cls === i.cls)).length;
    if (skipped + noHr > 0) {
      const why = [skipped ? `반을 정하지 않은 파일 ${skipped}개` : '', noHr ? `담임 명단에 없는 반의 파일 ${noHr}개` : ''].filter((x) => x).join(', ');
      if (!(await confirm(`나머지 파일을 반 폴더에 저장합니다.\n• ${why}는 저장하지 않습니다.`, '그래도 저장'))) return;
    }
    setLog([]);
    setBusy('저장하는 중...');
    const onLog = (t: string, l: string = 'info'): void => setLog((prev) => [...prev, { t, l }]);
    const out: IActResult[] = [];
    let offset = 0;
    /** 저장을 마친 활동: 담임 알림·올림 기록·감사 기록 */
    const finish = async (): Promise<void> => {
      if (notify && out.length) {
        setBusy('담임 선생님께 알림을 보내는 중...');
        await notifyTeachers(
          { graph, homerooms: data.homerooms, me: data.me, note, appLink: featureLink(appLink, 'homeroom'), onLog, ...notifyKnown },
          out.map((x) => ({ activity: x.activity, meta: x.meta, results: x.results }))
        );
      }
      out.forEach((x) => onSaved(year, x.activity, x.results, x.work && workRecord(x.work, x.results), x.meta));
      out.forEach((x) => audit('upload', '보고서 올림', x.results.length, `${x.activity} (${x.results.length}개 반)`));
    };
    try {
      for (let k = 0; k < ready.length; k++) {
        const { b, items, missing } = ready[k];
        const act = b.name.trim();
        setBusy(`저장하는 중: ${act}`);
        const base = offset;
        const meta: IActivityMeta = { description: b.description, areas: b.areas, remark: b.remark };
        const r = await runPlan(items, {
          graph,
          driveId: data.driveId,
          rootFolder: config.rootFolder,
          year,
          activity: act,
          homerooms: data.homerooms,
          me: data.me,
          meta,
          missing,
          onLog: (t, l) => onLog(`[${act}] ${t}`, l),
          onProgress: (done) => setProgress({ done: base + done, total })
        });
        offset += items.length;
        // 올린 원본을 그대로 백업
        setBusy(`원본 백업 중: ${act}`);
        // 다시 시도해도 같은 백업 폴더에 이어서 보관(같은 파일은 다시 만들지 않음)
        const stamp = backupStamps.current.get(b.id) || nowStamp();
        backupStamps.current.set(b.id, stamp);
        // 팀즈 과제는 원본이 팀즈에 그대로 있어 따로 백업하지 않는다
        const backup = b.files.length === 0 ? undefined : await backupOriginals(
          { graph, driveId: data.driveId, rootFolder: config.rootFolder, year, activity: act, me: data.me, onLog: (t, l) => onLog(`[${act}] ${t}`, l) },
          b.files.map((f) => ({ path: pathOf(f), data: () => f.arrayBuffer() })),
          () => {
            offset++;
            setProgress({ done: offset, total });
          },
          stamp
        );
        out.push({ activity: act, color: ACT_COLORS[blocks.indexOf(b) % ACT_COLORS.length], results: r, backup, meta, work: b.work });
      }
      await finish();
      setResults(out);
    } catch (e) {
      // 중간 활동이 멈춰도 앞서 저장을 마친 활동은 담임 알림·기록을 마친다(U-8)
      const done = out.length ? ` 앞서 저장을 마친 활동(${out.map((x) => x.activity).join(', ')})은 ${notify ? '담임 알림까지 ' : ''}마쳤습니다.` : '';
      setError(`${friendlyError(e)}${done}`);
      if (out.length) {
        try {
          await finish();
        } catch (e2) {
          onLog(`알림을 보내지 못했습니다: ${friendlyError(e2)}`, 'warn');
        }
        setResults(out);
      }
    } finally {
      setBusy(undefined);
      setProgress(undefined);
    }
  };

  /** 결과 화면에서 한 반에 알림을 (다시) 보낸다 */
  const notifyOne = async (x: IActResult, r: IClassResult): Promise<void> => {
    if (r.notifyMaybe && !(await askWith(maybeAskText([r.teacher || `${r.grade}학년 ${r.cls}반 담임`]), '그래도 보내기'))) return;
    const onLog = (t: string, l: string = 'info'): void => setLog((prev) => [...prev, { t, l }]);
    r.errors = r.errors.filter((e) => e.indexOf('알림 실패') !== 0);
    r.notifySkipped = false;
    await notifyTeachers(
      { graph, homerooms: data.homerooms, me: data.me, note, appLink: featureLink(appLink, 'homeroom'), onLog, force: true, ...notifyKnown },
      [{ activity: x.activity, meta: x.meta, results: [r] }]
    );
    setResults((prev) => (prev ? prev.slice() : prev));
  };

  /** 결과 화면에서 이번에 적은 미제출 표시를 바로 취소(잘못 고른 학생) */
  const cancelMissing = async (x: IActResult, r: IClassResult, labels: string[]): Promise<void> => {
    if (!labels.length) return;
    if (
      !(await askWith(
        `${r.grade}학년 ${r.cls}반 [${x.activity}] ${labels.join(', ')}의 미제출 표시를 취소합니다.\n` +
          "• 참여기록에는 '미제출 표시 취소'로 남습니다.\n" +
          '• 이미 보낸 채팅은 지워지지 않습니다. 필요하면 담임 선생님께 따로 알려 주세요.',
        '미제출 표시 취소하기',
        { cancelText: '닫기' }
      ))
    )
      return;
    r.errors = r.errors.filter((e) => e.indexOf('미제출 취소') !== 0);
    const hr = data.homerooms.find((h) => h.grade === r.grade && h.cls === r.cls);
    try {
      if (!hr) throw new Error('담임 정보를 찾지 못했습니다.');
      const n = await cancelNotSubmitted(graph, data.driveId, config.rootFolder, year, hr, labels.map((t) => t.split(' ')[0]), x.activity);
      if (!n) throw new Error('참여기록에서 그 줄을 찾지 못했습니다.');
      r.missingCanceled = [...(r.missingCanceled || []), ...labels];
      r.missing = (r.missing || []).filter((m) => labels.indexOf(m) < 0);
    } catch (e) {
      r.errors.push(`미제출 취소 실패: ${friendlyError(e)}`);
    }
    setResults((prev) => (prev ? prev.slice() : prev));
  };

  /** 전에 취소된 적이 있어 빠진 학생을 그래도 미제출로 적는다 */
  const recordAgain = async (x: IActResult, r: IClassResult): Promise<void> => {
    const labels = (r.missingSkip && r.missingSkip.canceled) || [];
    const hr = data.homerooms.find((h) => h.grade === r.grade && h.cls === r.cls);
    if (!labels.length || !hr) return;
    r.errors = r.errors.filter((e) => e.indexOf('미제출 다시 적기') !== 0);
    try {
      const studs = labels
        .map((t) => t.split(' ')[0])
        .map((id) => data.students.find((s) => toStudentId(s) === id) || refFromId(id))
        .filter((s): s is IStudent | IStudentRef => !!s);
      const added = await recordMissing(
        { graph, driveId: data.driveId, rootFolder: config.rootFolder, year, activity: x.activity, me: data.me, meta: x.meta, onLog: () => undefined },
        hr,
        studs
      );
      r.missing = [...(r.missing || []), ...added];
      if (added.length && r.notified === true) r.missingNote = '담임 선생님께는 이미 알림이 갔으니, 다시 적은 학생은 따로 알려 주세요.';
      if (r.missingSkip) r.missingSkip = { ...r.missingSkip, canceled: [] };
    } catch (e) {
      r.errors.push(`미제출 다시 적기 실패: ${friendlyError(e)}`);
    }
    setResults((prev) => (prev ? prev.slice() : prev));
  };

  const reset = (keepActivity = false): void => {
    setBlocks((prev) =>
      keepActivity
        ? prev.map((b) => ({ ...newBlock(b.name), id: b.id, description: b.description, areas: b.areas, remark: b.remark, kept: textSig(b) }))
        : [newBlock()]
    );
    setResults(undefined);
    setLog([]);
    setError(undefined);
    setNotice(undefined);
    setSelected(new Set());
    setNote('');
    setQuiz(undefined);
    backupStamps.current.clear();
  };

  const changeSource = async (v: 'pc' | 'teams'): Promise<void> => {
    // 넣어 둔 파일·가져온 보고서가 있으면 한 번 묻는다. 묻고 나서는 누른 때가 지나 권한 창이 막힐 수 있어 '수업 팀 불러오기' 단추부터
    const dirty = blocks.some((b) => !!b.work) || entered || !!quiz;
    if (dirty && !(await confirm('지금 넣은 활동과 파일을 비우고 바꿉니다.', '바꾸기'))) return;
    setWorkAsked(v === 'teams' && !dirty ? graph.askScopes(WORK_SCOPES) : undefined);
    reset(false);
    setSource(v);
  };

  /** '처음부터'·'다른 과제 고르기': 넣거나 고친 것이 있으면 한 번 묻고 비운다(R3I-1) */
  const startOver = async (message: string): Promise<void> => {
    if (entered && !(await confirm(message, '비우기'))) return;
    reset(false);
  };

  /** 고른 과제의 제출 파일을 분류 결과로 */
  const takeWork = (w: IWorkPicked): void => {
    if (w.kind === 'quiz') {
      setError(undefined);
      setQuiz(w);
      return;
    }
    const b = newBlock(workName(w));
    setBlocks([{ ...b, plan: w.result.plan, missing: w.result.missing, work: w }]);
    setSelected(new Set());
    setError(undefined);
    setYear(thisYear);
  };

  // ---------- 결과 화면 ----------
  if (results) {
    const flat = results.reduce<IClassResult[]>((a, x) => a.concat(x.results), []);
    const ok = flat.filter((r) => r.errors.length === 0).length;
    const fileCount = flat.reduce((n, r) => n + r.uploaded, 0);
    const classCount = new Set(flat.map((r) => classKey(r.grade, r.cls))).size;
    const sent = new Set(flat.filter((r) => r.notified === true).map((r) => classKey(r.grade, r.cls))).size;
    return (
      <>
        <Steps steps={byTeams ? WORK_STEPS : STEPS} current={4} />
        <div className={styles.hero}>
          <div className={styles.heroIcon}>{ok === flat.length ? '🎉' : '⚠️'}</div>
          <div>
            <h2>
              {ok !== flat.length
                ? '저장은 했지만 확인할 것이 있습니다'
                : fileCount === 0 && flat.some((r) => r.already)
                  ? '새로 저장한 파일은 없습니다(이미 모두 저장돼 있음)'
                  : '저장을 마쳤습니다!'}
            </h2>
            <p>
              {ok === flat.length && flat.some((r) => r.notifySkipped)
                ? '새로 저장한 것이 없는 반에는 알림을 보내지 않았습니다. 필요하면 표의 「💬 알림 보내기」를 눌러 주세요.'
                : ok === flat.length
                ? '담임 선생님들이 앱과 채팅에서 바로 확인할 수 있습니다.'
                : '아래 붉은 줄의 반을 확인해 주세요. 같은 파일을 다시 올리면 이미 저장된 파일은 그대로 두고 빠진 참여기록만 채웁니다. 알림이 안 간 반은 표의 「💬 알림 보내기」를 누르세요.'}
            </p>
          </div>
        </div>
        <div className={styles.stats}>
          <Stat icon="🗂️" label="활동" value={results.length} />
          <Stat icon="📄" label="저장한 파일" value={fileCount} />
          <Stat icon="🏫" label="반" value={classCount} />
          <Stat icon="💬" label="보낸 알림" value={sent} />
        </div>
        {byTeams ? (
          <p className={styles.muted}>나중에 새로 내거나 고쳐 낸 학생은 위 ‘내가 올린 기록’ 탭의 ‘새로 낸 것 확인’에서 그 학생만 더 보낼 수 있습니다. 원본은 팀즈 과제에 그대로 있습니다.</p>
        ) : (
          <Guide id="upload4" />
        )}
        {results.map((x) => (
          <div key={x.activity} className={styles.section} style={{ borderTop: `4px solid ${x.color}` }}>
            <h3 className={styles.h3}>
              <span className={styles.actDot} style={{ background: x.color }} />
              {x.activity}
            </h3>
            <ResultTable results={x.results} notify={notify} onNotify={(r) => notifyOne(x, r)} onCancelMissing={(r, labels) => cancelMissing(x, r, labels)} onRecordAgain={(r) => recordAgain(x, r)} />
            {x.backup && (
              <p className={styles.muted}>
                🗄️ 원본 {x.backup.saved}개를 백업 폴더에 보관했습니다.{' '}
                {x.backup.folderUrl && (
                  <ExternalFluentLink href={x.backup.folderUrl}>
                    백업 폴더 열기
                  </ExternalFluentLink>
                )}
              </p>
            )}
          </div>
        ))}
        <LogBox log={log} />
        <div className={styles.row}>
          {!byTeams && <PrimaryButton text="같은 활동으로 더 올리기" iconProps={{ iconName: 'Add' }} onClick={() => stay(() => reset(true))} />}
          <DefaultButton text="새 활동 올리기" iconProps={{ iconName: 'Refresh' }} onClick={() => stay(() => reset(false))} />
        </div>
        {confirmEl}
        {stayEl}
      </>
    );
  }

  return (
    <>
      <Steps steps={byTeams ? WORK_STEPS : STEPS} current={step} />
      {workOn && teamsWork!.adminView && <SubAdminNote name={WORK_NAME} view={teamsWork!.adminView} />}
      {workOn && <WorkSource value={source} disabled={running || !!busy || quizBusy} onChange={changeSource} />}
      {!byTeams && step === 0 && (
        <Guide id="upload1" />
      )}
      {!byTeams && step === 1 && (
        <Guide id="upload2" />
      )}
      {!byTeams && step === 2 && (
        <Guide id="upload3" />
      )}
      {error && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)} isMultiline>
          {error}
        </MessageBar>
      )}
      {notice && (
        <MessageBar messageBarType={MessageBarType.warning} onDismiss={() => setNotice(undefined)} isMultiline>
          {notice}
        </MessageBar>
      )}

      {/* 팀즈 과제: 수업 팀·과제 고르기 → 활동명·생기부 영역만 간단히 */}
      {byTeams && !planned && !quiz && <WorkPick graph={graph} data={data} history={history} asked={workAsked} onPicked={takeWork} />}
      {byTeams && quiz && (
        <>
          <div className={styles.row} style={{ alignItems: 'center' }}>
            <DefaultButton text="다른 과제 고르기" iconProps={{ iconName: 'Back' }} disabled={quizBusy} onClick={() => stay(() => reset(false))} />
            <span className={styles.muted}>
              📘 {quiz.team.displayName} › {quiz.assignment.title}
            </span>
          </div>
          <SurveyView graph={graph} config={config} data={data} appName={appName || ''} appLink={appLink} embedded quiz={quiz} onBusy={setQuizBusy} />
        </>
      )}
      {byTeams && planned && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            <span className={styles.badge}>1</span> 간단히 적기
            <span className={styles.muted} style={{ fontWeight: 400 }}>
              📘 {blocks[0].work!.team.displayName} › {blocks[0].work!.assignment.title}
            </span>
          </div>
          {mismatch.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              명단이 새 학년도로 바뀌었을 수 있습니다. 반 나누기는 지금 명단으로 하니 반을 꼭 확인해 주세요.
            </MessageBar>
          )}
          <ActivityBlock
            index={0}
            block={blocks[0]}
            color={ACT_COLORS[0]}
            known={known}
            others={[]}
            disabled={running}
            canRemove={false}
            noFiles
            onName={(name) => update(blocks[0].id, (x) => ({ ...x, name }))}
            onMeta={(m) => update(blocks[0].id, (x) => ({ ...x, ...m }))}
            graph={graph}
            onFiles={() => undefined}
            onRemoveFiles={() => undefined}
            onClear={() => undefined}
            onRemove={() => undefined}
            onBusy={setBusy}
            onError={setError}
            roster={data.students}
          />
          <div className={styles.row} style={{ alignItems: 'center' }}>
            <DefaultButton text="다른 과제 고르기" iconProps={{ iconName: 'Back' }} disabled={running} onClick={() => startOver('적은 내용과 고친 반을 비우고 과제를 다시 고릅니다.')} />
            {!namesOk && !badNames.length && <span className={styles.badText}>활동명을 적어 주세요.</span>}
            {badNames.length > 0 && <span className={styles.badText}>활동명 &apos;{badNames.join("', '")}&apos;은(는) 폴더 이름으로 쓸 수 없습니다. 글자나 숫자를 넣어 주세요.</span>}
          </div>
        </div>
      )}

      {/* ① 활동 정보 + ② 파일 선택 */}
      {!byTeams && (
      <div className={styles.section}>
        <div className={styles.sectionTitle}>
          <span className={styles.badge}>1</span> 활동과 파일
          <Dropdown
            ariaLabel="학년도"
            selectedKey={year}
            onChange={(_, o) => o && setYear(Number(o.key))}
            options={[thisYear - 1, thisYear, thisYear + 1].map((y) => ({ key: y, text: `${y}학년도` }))}
            styles={{ root: { width: 130, marginLeft: 'auto' } }}
            disabled={running}
          />
        </div>
        {mismatch.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            명단이 새 학년도로 바뀌었을 수 있습니다. {year}학년도 폴더의 담임과 지금 명단의 담임이 다른 반이 있습니다. 반 나누기는 지금 명단으로 하니 반을 꼭 확인해 주세요.
            {mismatch.map((m) => (
              <div key={m.folder}>
                • {m.hr.grade}학년 {m.hr.cls}반: 폴더 {m.folder} / 명단 {m.hr.teacherName}
              </div>
            ))}
          </MessageBar>
        )}
        {year !== thisYear && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            {year}학년도를 골랐습니다. 반 나누기와 미제출 표시는 <b>지금 명단({thisYear}학년도)의 반·담임·학번</b>으로 하니, 학년이 바뀐 학생은 다른 반으로 갈 수 있습니다. 지난 학년도 보고서라면 반을 꼭 확인해 주세요.
          </MessageBar>
        )}
        {blocks.map((b, idx) => (
          <ActivityBlock
            key={b.id}
            index={idx}
            block={b}
            color={ACT_COLORS[idx % ACT_COLORS.length]}
            known={known}
            others={blocks.filter((x) => x.id !== b.id).map((x) => x.name.trim())}
            disabled={running}
            canRemove={blocks.length > 1}
            onName={(name) => update(b.id, (x) => ({ ...x, name }))}
            onMeta={(m) => update(b.id, (x) => ({ ...x, ...m }))}
            graph={graph}
            onFiles={(list) => addFiles(b.id, list)}
            onRemoveFiles={(rm) => update(b.id, (x) => ({ ...x, files: x.files.filter((f) => !rm.has(f)), plan: undefined }))}
            onClear={() => update(b.id, (x) => ({ ...x, files: [], plan: undefined }))}
            onRemove={() => setBlocks((prev) => prev.filter((x) => x.id !== b.id))}
            onBusy={setBusy}
            onError={setError}
            onNotice={setNotice}
            roster={data.students}
          />
        ))}
        <div className={styles.row} style={{ alignItems: 'center' }}>
          <DefaultButton
            text="다른 활동 추가"
            iconProps={{ iconName: 'Add' }}
            disabled={running}
            onClick={() => setBlocks((prev) => [...prev, newBlock()])}
          />
          <PrimaryButton
            text={planned ? '다시 분류하기' : '분류 미리보기'}
            iconProps={{ iconName: 'BulletedList' }}
            disabled={!filled.length || !!busy}
            onClick={analyze}
          />
          {filled.length > 0 && !namesOk && !badNames.length && <span className={styles.badText}>파일을 넣은 활동의 이름을 모두 적어 주세요.</span>}
          {badNames.length > 0 && (
            <span className={styles.badText}>활동명 &apos;{badNames.join("', '")}&apos;은(는) 폴더 이름으로 쓸 수 없습니다. 글자나 숫자를 넣어 주세요.</span>
          )}
          {dupNames && <span className={styles.badText}>같은 활동명이 두 번 있습니다. 하나로 합치거나 이름을 바꿔 주세요.</span>}
        </div>
      </div>
      )}

      {totalSize > BIG_TOTAL && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          파일이 모두 {Math.round(totalSize / 1024 / 1024)}MB로 아주 큽니다. 브라우저가 멈출 수 있으니 반이나 활동별로 나눠서 올려 주세요.
        </MessageBar>
      )}

      {busy && !running && <Spinner size={SpinnerSize.medium} label={busy} />}

      {/* ③ 분류 확인 */}
      {planned && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            <span className={styles.badge}>2</span> {byTeams ? '가져온 보고서 확인' : '분류 결과'}
            <span className={styles.muted} style={{ fontWeight: 400 }}>
              활동 {filled.length}개 · 파일 {allItems.length}개
              {allItems.some((i) => !i.grade) && (
                <span className={styles.badText}> · 반 미지정 {allItems.filter((i) => !i.grade).length}개</span>
              )}
            </span>
          </div>

          {selected.size > 0 && (
            <div className={styles.bulkBar}>
              <span>선택한 파일 {selected.size}개를</span>
              <Dropdown
                placeholder="반 고르기"
                options={classOptions}
                selectedKey={bulkTarget}
                onChange={(_, o) => o && setBulkTarget(String(o.key))}
                styles={{ root: { width: 220 } }}
                disabled={running}
              />
              <PrimaryButton
                text="옮기기"
                disabled={!bulkTarget || running}
                onClick={() => {
                  moveItems(Array.from(selected), bulkTarget as string);
                  setSelected(new Set());
                }}
              />
              <DefaultButton text="선택 해제" onClick={() => setSelected(new Set())} disabled={running} />
            </div>
          )}

          {filled.map((b) => {
            const plan = b.plan as IPlan;
            const groups = groupByClass(plan.items, data.homerooms);
            const color = ACT_COLORS[blocks.indexOf(b) % ACT_COLORS.length];
            const card = (g: IGroup): React.ReactElement => (
              <ClassCard
                key={g.key}
                group={g}
                selected={selected}
                onToggle={toggle}
                onToggleAll={(on) => g.items.forEach((i) => toggle(i.id, on))}
                classOptions={classOptions}
                onMove={(id, key) => moveItems([id], key)}
                onRemove={removeItem}
                locked={running}
                isMine={!!g.hr && mine.some((h) => h.grade === g.hr!.grade && h.cls === g.hr!.cls)}
                startOpen={!!b.work}
              />
            );
            const excelWarnings = plan.excels.flatMap((e) =>
              e.analysis.sheets
                .filter((s) => s.mode === 'unknown' || s.unassignedRows.length > 0)
                .map((s) => ({ excel: e, sheet: s }))
            );
            return (
              <div key={b.id} className={styles.actPlan} style={{ borderColor: color }}>
                <h3 className={styles.h3}>
                  <span className={styles.actDot} style={{ background: color }} />
                  {b.name.trim() || <span className={styles.badText}>(활동명 없음)</span>}
                  <span className={styles.muted} style={{ fontWeight: 400 }}>
                    {' '}
                    · 파일 {plan.items.length}개 · {groups.filter((g) => g.key !== UNASSIGNED).length}개 반
                  </span>
                </h3>
                {(plan.warnings || []).length > 0 && (
                  <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                    <ul className={styles.plainList}>
                      {(plan.warnings || []).map((w, i) => (
                        <li key={i}>{w}</li>
                      ))}
                    </ul>
                  </MessageBar>
                )}
                {excelWarnings.map(({ excel, sheet }) => (
                  <MessageBar key={excel.key + sheet.name} messageBarType={MessageBarType.warning} isMultiline>
                    <b>{excel.fileName}</b> › 시트 <b>{sheet.name}</b>:{' '}
                    {sheet.mode === 'unknown'
                      ? sheet.why
                        ? sheet.why
                        : sheet.hits.length === 1
                        ? '한 행에서만 학번을 읽어 여러 반이 섞였는지 알 수 없습니다. 학번(또는 이름)이 있는 열을 골라 주세요.'
                        : '학생을 구분할 열을 찾지 못했습니다.'
                      : `${sheet.unassignedRows.length}개 행의 반을 찾지 못해 반별 파일에서 빠졌습니다(행 ${sheet.unassignedRows.slice(0, 8).join(', ')}${sheet.unassignedRows.length > 8 ? ' …' : ''}). 원본은 백업 폴더에 그대로 보관됩니다.`}
                    {sheet.columns.length > 0 && (
                      <Dropdown
                        placeholder="학번(또는 이름)이 있는 열 고르기"
                        options={sheet.columns.map((c) => ({ key: c.index, text: c.title }))}
                        selectedKey={sheet.chosenCol || undefined}
                        onChange={(_, o) => o && chooseColumn(b.id, excel.key, sheet.name, Number(o.key))}
                        styles={{ root: { maxWidth: 320, marginTop: 4 } }}
                        disabled={running || !!busy}
                      />
                    )}
                  </MessageBar>
                ))}
                {b.work ? (
                  <WorkSummary
                    picked={b.work}
                    items={plan.items}
                    missing={b.work.result.missing}
                    roster={data.students}
                    homerooms={data.homerooms}
                    tellMissing={(b.missing || []).length > 0}
                    disabled={running}
                    onTellMissing={(on) => update(b.id, (x) => ({ ...x, missing: on ? x.work!.result.missing : [] }))}
                    renderClass={(key) => groups.filter((g) => g.key === key).map(card)}
                  />
                ) : (
                  <div className={styles.cardGrid}>{groups.map(card)}</div>
                )}
                {!b.work && <MissingPanel
                  activity={b.name.trim()}
                  items={plan.items}
                  missing={b.missing || []}
                  students={data.students}
                  homerooms={data.homerooms}
                  disabled={running}
                  onChange={(ids) => update(b.id, (x) => ({ ...x, missing: ids }))}
                />}
              </div>
            );
          })}

          <ChatPreview
            blocks={filled}
            homerooms={data.homerooms}
            roster={data.students}
            uploader={data.me.displayName}
            myClasses={mine}
            checking={judge.pending}
            notify={notify}
            setNotify={setNotify}
            note={note}
            setNote={setNote}
            disabled={running}
            appLink={appLink}
          />

          {/* ④ 저장 */}
          {running && progress!.total === 0 ? (
            <Spinner size={SpinnerSize.medium} label={busy} />
          ) : running ? (
            <ProgressIndicator
              label={busy}
              description={`${progress!.done} / ${progress!.total}개 처리`}
              percentComplete={progress!.total ? progress!.done / progress!.total : undefined}
            />
          ) : (
            <div className={styles.row} style={{ marginTop: 16, alignItems: 'center' }}>
              <PrimaryButton
                text={notify ? '저장하고 알림 보내기' : '저장하기'}
                iconProps={{ iconName: 'CloudUpload' }}
                disabled={!!busy || !namesOk || dupNames || (!allItems.some((i) => i.grade && i.cls) && !anyMissing)}
                onClick={run}
              />
              <DefaultButton text="처음부터" onClick={() => startOver('지금 넣은 활동과 파일을 비우고 처음부터 다시 합니다.')} disabled={!!busy} />
            </div>
          )}
          <p className={styles.muted}>저장 위치: 문서 › {config.rootFolder} › {year}학년도 › 학년반(담임) › 활동명</p>
        </div>
      )}

      {log.length > 0 && <LogBox log={log} />}
      {confirmEl}
      {stayEl}
    </>
  );
}

function Stat({ icon, label, value }: { icon: string; label: string; value: number }): React.ReactElement {
  return (
    <div className={styles.stat}>
      <span className={styles.statIcon}>{icon}</span>
      <div>
        <div className={styles.statValue}>{value}</div>
        <div className={styles.muted}>{label}</div>
      </div>
    </div>
  );
}

// ---------- 활동 묶음(이름 + 파일) ----------

function ActivityBlock({
  index,
  block,
  color,
  known,
  others,
  disabled,
  canRemove,
  onName,
  onMeta,
  graph,
  onFiles,
  onRemoveFiles,
  onClear,
  onRemove,
  onBusy,
  onError,
  onNotice,
  roster,
  noFiles
}: {
  index: number;
  block: IActBlock;
  color: string;
  known: string[];
  others: string[];
  disabled: boolean;
  canRemove: boolean;
  onName: (s: string) => void;
  onMeta: (m: IActivityMeta) => void;
  graph: Graph;
  onFiles: (f: File[]) => void;
  onRemoveFiles: (rm: Set<File>) => void;
  onClear: () => void;
  onRemove: () => void;
  onBusy: (s: string | undefined) => void;
  onError: (s: string) => void;
  /** 오류가 아닌 안내(노란 막대, R2U-17). 없으면 onError로 */
  onNotice?: (s: string) => void;
  /** 학생 명단(Copilot에 보낼 파일 이름에서 학생 이름을 가릴 때) */
  roster?: IStudent[];
  /** 파일 넣는 칸 없이(팀즈 과제에서 가져온 묶음) */
  noFiles?: boolean;
}): React.ReactElement {
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const folderRef = React.useRef<HTMLInputElement>(null);
  const name = block.name;

  // React 타입에 없는 webkitdirectory 속성은 직접 붙인다
  React.useEffect(() => {
    const el = folderRef.current;
    if (el) {
      el.setAttribute('webkitdirectory', '');
      el.setAttribute('directory', '');
    }
  }, []);

  const options: IComboBoxOption[] = React.useMemo(
    () => known.filter((k) => others.indexOf(k) < 0).map((k) => ({ key: k, text: k })),
    [known, others]
  );
  const similar = React.useMemo(() => similarNames(name, known), [name, known]);

  const fromInput = (list: FileList | null): void => {
    if (list && list.length) onFiles(filesFromInput(list));
  };

  return (
    <div className={styles.actBlock} style={{ borderLeftColor: color }}>
      <div className={styles.actHead}>
        <span className={styles.actNum} style={{ background: color }}>
          {index + 1}
        </span>
        <AppComboBox
          ariaLabel={`활동 ${index + 1} 이름`}
          allowFreeform
          autoComplete="on"
          placeholder={known.length ? '활동명을 새로 쓰거나 이미 있는 활동에서 고르세요' : '활동명 (예: 과학 탐구 보고서)'}
          options={options}
          text={name}
          onChange={(_, o, __, v) => onName(o ? String(o.text) : v || '')}
          onInputValueChange={(v) => onName(v)}
          styles={{ root: { flex: 1, minWidth: 200 }, container: { flex: 1, minWidth: 200 } }}
          disabled={disabled}
        />
        {canRemove && (
          <button type="button" className={styles.chipX} title="이 활동 빼기" aria-label="이 활동 빼기" disabled={disabled} onClick={onRemove}>
            ✕
          </button>
        )}
      </div>
      {name.trim() && known.indexOf(name.trim()) >= 0 && (
        <p className={styles.okText}>✓ 이미 있는 활동입니다. 같은 활동 폴더에 이어서 저장합니다.</p>
      )}
      {similar.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          비슷한 활동명이 이미 있습니다. 같은 활동이면 그 이름을 눌러 맞춰 주세요(다르면 반마다 폴더가 따로 생깁니다):{' '}
          {similar.slice(0, 5).map((s, i) => (
            <React.Fragment key={s}>
              {i > 0 && ', '}
              <Link onClick={() => onName(s)}>{s}</Link>
            </React.Fragment>
          ))}
        </MessageBar>
      )}

      <ActivityMeta block={block} onMeta={onMeta} graph={graph} disabled={disabled} roster={roster} />

      {!noFiles && (<>
      <div
        className={`${styles.drop} ${dragOver ? styles.active : ''}`}
        role="button"
        tabIndex={0}
        onClick={() => !disabled && inputRef.current?.click()}
        onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && inputRef.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDragOver(true);
        }}
        onDragLeave={() => setDragOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragOver(false);
          if (disabled) return;
          onBusy('폴더를 읽는 중...');
          const failed: string[] = [];
          filesFromDrop(e.dataTransfer, failed)
            .then((list) => {
              onFiles(list);
              if (failed.length) (onNotice || onError)(dropSkippedNotice(failed));
            })
            .catch((err: unknown) => onError(`폴더를 읽지 못했습니다: ${friendlyError(err)}`))
            .finally(() => onBusy(undefined));
        }}
      >
        <div className={styles.dropIcon}>{dragOver ? '📥' : '📂'}</div>
        <div>
          <b>파일이나 폴더를 여기로 끌어 놓으세요</b>
        </div>
        <div className={styles.muted}>또는 눌러서 파일 고르기 · hwp, hwpx, 엑셀, pdf, zip, 폴더(하위 폴더까지)</div>
      </div>
      <div className={styles.row} style={{ alignItems: 'center' }}>
        <DefaultButton text="파일 고르기" iconProps={{ iconName: 'Page' }} disabled={disabled} onClick={() => inputRef.current?.click()} />
        <DefaultButton
          text="폴더 고르기"
          iconProps={{ iconName: 'FabricFolder' }}
          disabled={disabled}
          onClick={() => folderRef.current?.click()}
        />
        {block.files.length > 0 && <span className={styles.muted}>파일 {block.files.length}개</span>}
      </div>
      <input
        ref={inputRef}
        type="file"
        multiple
        accept={ACCEPT}
        style={{ display: 'none' }}
        onChange={(e) => {
          fromInput(e.target.files);
          e.target.value = '';
        }}
      />
      <input
        ref={folderRef}
        type="file"
        multiple
        style={{ display: 'none' }}
        onChange={(e) => {
          fromInput(e.target.files);
          e.target.value = '';
        }}
      />
      {block.files.length > 0 && (
        <p className={styles.chips}>
          {fileChips(block.files).map((t, i) => (
            <span key={i} title={t.title} className={styles.chip}>
              {t.text}
              <button
                type="button"
                className={styles.chipX}
                aria-label={`${t.title} 빼기`}
                title="목록에서 빼기"
                disabled={disabled}
                onClick={() => onRemoveFiles(t.remove)}
              >
                ✕
              </button>
            </span>
          ))}{' '}
          <Link onClick={onClear} disabled={disabled}>
            모두 지우기
          </Link>
        </p>
      )}
      </>)}
    </div>
  );
}

// ---------- 활동 설명·생기부 영역·비고 ----------

/** 자주 쓰는 요청 사항(누르면 요청 칸에 덧붙음) */
const REQ_CHIPS = ['생기부 문체(~함, ~임)로', '3문장 이내로 짧게', '자세하게 5문장 정도', '개조식으로', '탐구 과정을 강조해서', '학생 역량(협업·창의성 등) 중심으로'];

function copilotPrompt(b: IActBlock, request: string, roster: IStudent[]): string {
  // 파일 이름의 학생 이름·학번은 가리고 보낸다(U-18)
  const names = b.files.slice(0, 40).map((f) => maskStudents(pathOf(f), roster));
  const draft = (b.description || '').trim();
  const req = request.trim();
  return [
    '다음은 고등학교 교사가 학생들의 활동 보고서를 걷은 활동입니다.',
    `활동명: ${b.name.trim() || '(없음)'}`,
    b.areas && b.areas.length ? `생활기록부 영역: ${b.areas.join(', ')}` : '',
    b.files.length ? `제출 파일 ${b.files.length}개의 이름 예시:` : '',
    ...names.map((n) => `- ${n}`),
    '',
    draft ? `\n지금 적어 둔 활동 설명(이것을 바탕으로 다듬어 주세요):\n${draft}` : '',
    '',
    '이 활동을 담임 교사에게 소개하는 "활동 설명"을 한국어로 써 주세요.',
    req ? '' : '분량은 2~3문장, 200자 안팎으로 해 주세요.',
    '활동의 목적과 학생들이 한 일을 중심으로 쓰고, 학생 이름이나 학번은 쓰지 마세요.',
    req ? `\n반드시 지킬 교사의 요청 사항:\n${req}` : '',
    '',
    '설명 문장만 답하고 다른 말은 덧붙이지 마세요.'
  ]
    .filter((x) => x !== '')
    .join('\n');
}

function cleanCopilot(text: string): string {
  return text
    .replace(/\[\^?\d+\^?\]/g, '') // 인용 표시 제거
    .replace(/\*\*/g, '')
    .replace(/^["“]|["”]$/g, '')
    .trim();
}

function ActivityMeta({
  block,
  onMeta,
  graph,
  disabled,
  roster
}: {
  block: IActBlock;
  onMeta: (m: IActivityMeta) => void;
  graph: Graph;
  disabled: boolean;
  roster?: IStudent[];
}): React.ReactElement {
  const has = !!(block.description || (block.areas && block.areas.length) || block.remark);
  const [open, setOpen] = React.useState(has);
  const [asking, setAsking] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const areas = block.areas || [];
  const [request, setRequest] = React.useState<string>(() => userGet('copilotRequest') || '');
  const [showReq, setShowReq] = React.useState(false); // 요청 사항 창
  const saveRequest = (v: string): void => {
    setRequest(v);
    userSet('copilotRequest', v);
  };

  const ask = async (): Promise<void> => {
    setShowReq(false);
    setErr(undefined);
    setAsking(true);
    try {
      const a = cleanCopilot(await graph.askCopilot(copilotPrompt(block, request, roster || [])));
      if (!a) throw new Error('Copilot이 빈 답을 보냈습니다.');
      onMeta({ description: a });
    } catch (e) {
      const m = (e as Error).message || String(e);
      // 서버가 보낸 긴 응답(JSON)은 보여 주지 않는다
      setErr(
        /403|Forbidden|licen/i.test(m)
          ? 'Copilot을 쓸 수 없습니다. Copilot으로 채우기 기능은 부장 선생님만 가능합니다(Microsoft 365 Copilot 라이선스가 있는 계정만 쓸 수 있습니다).'
          : hasKorean(m)
            ? `Copilot 요청에 실패했습니다. ${m}`
            : // 영어 원문은 첫 줄에 두지 않고 접은 '관리자용 자세히'로(R5U-12). 서버가 보낸 긴 응답(JSON)은 붙이지 않는다
              withDetail('Copilot 요청에 실패했습니다. 잠시 뒤 다시 해 보세요.', m.charAt(0) !== '{' ? m : '', 200)
      );
    } finally {
      setAsking(false);
    }
  };

  if (!open)
    return (
      <button type="button" className={styles.metaOpen} onClick={() => setOpen(true)} disabled={disabled}>
        <span className={styles.metaOpenIcon}>📝</span>
        <span>
          <b>활동 설명 · 생기부 영역 · 비고 적기</b> <span className={styles.metaOpenTag}>선택</span>
          <span className={styles.metaOpenSub}>적으면 담임 선생님 알림과 참여기록에 함께 남습니다. ✨ Copilot이 설명 초안을 써 줄 수도 있습니다(부장 선생님만).</span>
        </span>
        <span className={styles.metaOpenPlus}>＋</span>
      </button>
    );
  return (
    <div className={styles.metaBox}>
      <div className={styles.metaHead}>
        <span>📝 활동 정보 (모두 선택 사항, 참여기록과 알림에 함께 남습니다)</span>
        {!has && <Link onClick={() => setOpen(false)}>접기</Link>}
      </div>
      <div className={styles.metaDesc}>
        <TextField
          label="활동 설명"
          placeholder="예: 생명과학 실험 결과를 바탕으로 탐구 보고서를 작성함"
          multiline
          autoAdjustHeight
          value={block.description || ''}
          onChange={(_, v) => onMeta({ description: v || '' })}
          disabled={disabled || asking}
          styles={{ root: { flex: 1 } }}
        />
        <DefaultButton
          className={styles.copilotBtn}
          text={asking ? 'Copilot이 쓰는 중...' : block.description && block.description.trim() ? '✨ Copilot으로 다듬기' : '✨ Copilot으로 채우기'}
          disabled={disabled || asking || (!block.name.trim() && !block.files.length)}
          title="활동명과 파일 이름(학생 이름·학번은 가림)을 Copilot에 보내 설명 초안을 받습니다"
          onClick={() => setShowReq(true)}
        />
      </div>
      <p className={styles.copilotNote}>※ Copilot으로 채우기 기능은 부장 선생님만 가능합니다.</p>
      <Dialog
        hidden={!showReq}
        onDismiss={() => setShowReq(false)}
        minWidth={360}
        maxWidth={560}
        dialogContentProps={{
          type: DialogType.normal,
          title: block.description && block.description.trim() ? '✨ Copilot으로 다듬기' : '✨ Copilot으로 채우기',
          subText: '※ Copilot으로 채우기 기능은 부장 선생님만 가능합니다. 요청 사항(선택): 원하는 문체나 분량, 강조할 점을 적어 주세요. 비워 두면 2~3문장으로 씁니다.'
        }}
      >
        <div className={styles.reqDialog}>
          <TextField
            placeholder="예: 생기부 진로 영역에 쓸 수 있게 ~함 체로, 3문장, 탐구 과정과 발표 활동을 강조"
            multiline
            autoAdjustHeight
            value={request}
            onChange={(_, v) => saveRequest(v || '')}
            disabled={disabled || asking}
          />
          <div className={styles.reqChips}>
            {REQ_CHIPS.map((c) => (
              <button
                key={c}
                type="button"
                disabled={disabled || asking}
                onClick={() => saveRequest(request.trim() ? `${request.trim()}, ${c}` : c)}
              >
                ＋ {c}
              </button>
            ))}
            {request && (
              <Link onClick={() => saveRequest('')} disabled={disabled || asking}>
                비우기
              </Link>
            )}
          </div>
          <p className={styles.muted} style={{ margin: '8px 0 0' }}>
            요청 사항은 이 브라우저에 기억해 두고 다음에도 씁니다.
            {block.description && block.description.trim() ? ' 지금 적힌 설명을 바탕으로 다듬습니다.' : ''}
          </p>
        </div>
        <DialogFooter>
          <PrimaryButton text="✨ Copilot으로 쓰기" onClick={ask} />
          <DefaultButton text="취소" onClick={() => setShowReq(false)} />
        </DialogFooter>
      </Dialog>
      {asking && <Spinner size={SpinnerSize.small} label="Copilot에게 묻는 중..." labelPosition="right" />}
      {err && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setErr(undefined)}>
          <DetailText text={err} />
        </MessageBar>
      )}
      <div className={styles.metaRow}>
        <span className={styles.metaLabel}>생기부 영역</span>
        {RECORD_AREAS.map((a) => (
          <Checkbox
            key={a}
            label={a}
            checked={areas.indexOf(a) >= 0}
            disabled={disabled}
            onChange={(_, c) => onMeta({ areas: c ? [...areas, a] : areas.filter((x) => x !== a) })}
          />
        ))}
      </div>
      <TextField
        label="비고"
        placeholder="예: 우수 사례 3명 따로 표시함"
        value={block.remark || ''}
        onChange={(_, v) => onMeta({ remark: v || '' })}
        disabled={disabled}
      />
    </div>
  );
}

/** 올릴 목록 표시: 폴더에서 온 파일은 폴더별로 묶어 '📁 이름 (n개)'로. remove는 지울 파일들 */
function fileChips(files: File[]): { text: string; title: string; remove: Set<File> }[] {
  const folders = new Map<string, Set<File>>();
  const out: { text: string; title: string; remove: Set<File> }[] = [];
  files.forEach((f) => {
    const p = pathOf(f);
    const i = p.indexOf('/');
    if (i > 0) {
      const k = p.slice(0, i);
      folders.set(k, (folders.get(k) || new Set<File>()).add(f));
    } else out.push({ text: f.name, title: f.name, remove: new Set([f]) });
  });
  folders.forEach((set, name) => out.unshift({ text: `📁 ${name} (파일 ${set.size}개)`, title: name, remove: set }));
  return out;
}

function notifyText(n: boolean | 'self', notify: boolean, skipped?: boolean): string {
  if (n === 'self') return '본인 반(보내지 않음)';
  if (n) return '보냄';
  if (skipped) return '새 파일 없어 안 보냄';
  return notify ? '실패' : '끔';
}

function ResultTable({
  results,
  notify,
  onNotify,
  onCancelMissing,
  onRecordAgain
}: {
  results: IClassResult[];
  notify: boolean;
  /** 알림이 안 간 반에 지금 보내기 */
  onNotify?: (r: IClassResult) => Promise<void>;
  /** 이번에 적은 미제출 표시 취소(학생 하나씩) */
  onCancelMissing?: (r: IClassResult, labels: string[]) => Promise<void>;
  /** 취소된 적이 있어 빠진 학생을 그래도 미제출로 적기 */
  onRecordAgain?: (r: IClassResult) => Promise<void>;
}): React.ReactElement {
  const [sending, setSending] = React.useState<string | undefined>();
  useLeaveGuard(!!sending, 'upload');
  return (
    <>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>반</th>
              <th>담임</th>
              <th>파일</th>
              <th>학생</th>
              <th>알림</th>
              <th>폴더</th>
            </tr>
          </thead>
          <tbody>
            {results.map((r) => (
              <tr key={`${r.grade}-${r.cls}`} className={r.errors.length ? styles.bad : undefined}>
                <td style={{ whiteSpace: 'nowrap' }}>
                  {r.grade}학년 {r.cls}반
                </td>
                <td style={{ whiteSpace: 'nowrap' }}>{r.teacher || '-'}</td>
                <td>
                  {r.uploaded}개{r.already ? ` (+ 이미 있던 ${r.already}개)` : ''}
                </td>
                <td>
                  보고서 {r.students.length}명
                  {(r.missing || []).length > 0 && (
                    <div className={styles.chips} style={{ marginTop: 4 }}>
                      <span className={styles.missCount}>🙋 미제출 {(r.missing || []).length}명</span>{' '}
                      {(r.missing || []).map((m) => (
                        <span key={m} className={`${styles.tag} ${styles.chip} ${styles.missChip}`} style={{ whiteSpace: 'nowrap' }}>
                          {m}
                          {onCancelMissing && (
                            <button
                              type="button"
                              className={styles.chipX}
                              title="이 학생의 미제출 표시 취소"
                              aria-label={`${m} 미제출 표시 취소`}
                              disabled={!!sending}
                              onClick={() => {
                                setSending(`c${m}`);
                                onCancelMissing(r, [m])
                                  .catch(() => undefined)
                                  .finally(() => setSending(undefined));
                              }}
                            >
                              ✕
                            </button>
                          )}
                        </span>
                      ))}
                    </div>
                  )}
                  {r.missingNote && <div className={styles.muted}>{r.missingNote}</div>}
                  {(r.missingCanceled || []).length > 0 && (
                    <div className={styles.muted}>미제출 표시를 취소함: {(r.missingCanceled || []).join(', ')}</div>
                  )}
                  {r.missingSkip && r.missingSkip.already.length > 0 && (
                    <div className={styles.muted}>이미 보고서를 내서 미제출로 적지 않음: {r.missingSkip.already.join(', ')}</div>
                  )}
                  {r.missingSkip && r.missingSkip.marked.length > 0 && (
                    <div className={styles.muted}>이미 미제출로 적혀 있음: {r.missingSkip.marked.join(', ')}</div>
                  )}
                  {r.missingSkip && r.missingSkip.canceled.length > 0 && (
                    <div className={styles.muted}>
                      전에 미제출 표시가 취소돼 적지 않음: {r.missingSkip.canceled.join(', ')}
                      {onRecordAgain && (
                        <button
                          type="button"
                          className={styles.pillBtn}
                          disabled={!!sending}
                          onClick={() => {
                            setSending(`r${r.grade}-${r.cls}`);
                            onRecordAgain(r)
                              .catch(() => undefined)
                              .finally(() => setSending(undefined));
                          }}
                        >
                          {sending === `r${r.grade}-${r.cls}` ? '적는 중…' : '그래도 미제출로 적기'}
                        </button>
                      )}
                    </div>
                  )}
                </td>
                <td>
                  {notifyText(r.notified, notify, r.notifySkipped)}
                  {onNotify && r.notified === false && (r.uploaded + (r.already || 0) > 0 || (r.missing || []).length > 0) && (
                    <>
                      {' '}
                      <button
                        type="button"
                        className={styles.pillBtn}
                        disabled={!!sending}
                        onClick={() => {
                          setSending(`${r.grade}-${r.cls}`);
                          onNotify(r)
                            .catch(() => undefined)
                            .finally(() => setSending(undefined));
                        }}
                      >
                        {sending === `${r.grade}-${r.cls}` ? '보내는 중…' : '💬 알림 보내기'}
                      </button>
                    </>
                  )}
                </td>
                <td>
                  {r.folderUrl ? (
                    <ExternalFluentLink href={r.folderUrl}>
                      열기
                    </ExternalFluentLink>
                  ) : (
                    '-'
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {results.some((r) => r.errors.length) && (
        <ul className={styles.errText}>
          {results.flatMap((r) =>
            r.errors.map((e, i) => <li key={`${r.grade}-${r.cls}-${i}`}>{`${r.grade}학년 ${r.cls}반: ${e}`}</li>)
          )}
        </ul>
      )}
    </>
  );
}

// ---------- 반별 카드 ----------

interface IGroup {
  key: string;
  title: string;
  hr?: IHomeroom;
  items: IPlanItem[];
  students: string[];
}

function groupByClass(items: IPlanItem[], homerooms: IHomeroom[]): IGroup[] {
  const map = new Map<string, IPlanItem[]>();
  items.forEach((i) => {
    const k = i.grade && i.cls ? classKey(i.grade, i.cls) : UNASSIGNED;
    map.set(k, [...(map.get(k) || []), i]);
  });
  const out: IGroup[] = Array.from(map.entries()).map(([key, list]) => {
    const hr = key === UNASSIGNED ? undefined : homerooms.find((h) => classKey(h.grade, h.cls) === key);
    const studs = new Set<string>();
    list.forEach((i) => i.students.forEach((s) => studs.add(studentText(s))));
    let title = '반 미지정';
    if (key !== UNASSIGNED) {
      const [g, c] = key.split('-');
      title = `${g}학년 ${c}반`;
    }
    return { key, title, hr, items: list, students: Array.from(studs).sort() };
  });
  return out.sort((a, b) => {
    if (a.key === UNASSIGNED) return -1;
    if (b.key === UNASSIGNED) return 1;
    const [ag, ac] = a.key.split('-').map(Number);
    const [bg, bc] = b.key.split('-').map(Number);
    return ag - bg || ac - bc;
  });
}

const GRADE_CLASS = ['', 'g1', 'g2', 'g3'];

function ClassCard({
  group,
  selected,
  onToggle,
  onToggleAll,
  classOptions,
  onMove,
  onRemove,
  locked,
  isMine,
  startOpen
}: {
  group: IGroup;
  selected: Set<string>;
  onToggle: (id: string, on: boolean) => void;
  onToggleAll: (on: boolean) => void;
  classOptions: IDropdownOption[];
  onMove: (id: string, key: string) => void;
  onRemove: (id: string) => void;
  /** 올리는 중: 고치는 단추를 모두 막는다(U-6: 실행 중 목록이 바뀌어 결과와 화면이 어긋나지 않게) */
  locked?: boolean;
  isMine: boolean;
  /** 처음부터 펼쳐 둘지(팀즈 과제 표에서 반을 눌러 연 카드) */
  startOpen?: boolean;
}): React.ReactElement {
  const unassigned = group.key === UNASSIGNED;
  // 담임 명단에 없는 반(졸업·삭제 반)은 저장되지 않으므로 반 미지정처럼 다시 고르게 한다
  const noHr = !unassigned && !group.hr;
  const bad = unassigned || noHr;
  const [open, setOpen] = React.useState(bad || !!startOpen || group.items.length <= 4);
  const allOn = group.items.every((i) => selected.has(i.id));
  const gradeCls = group.hr ? (styles as unknown as Record<string, string>)[GRADE_CLASS[group.hr.grade]] || '' : '';
  return (
    <div className={`${styles.classCard} ${bad ? styles.cardBad : gradeCls}`}>
      <div className={styles.cardHead}>
        <Checkbox checked={allOn} onChange={(_, c) => onToggleAll(!!c)} ariaLabel={`${group.title} 전체 선택`} disabled={locked} />
        <div style={{ flex: 1, minWidth: 0 }}>
          <strong>{bad ? '⚠️ ' : ''}{group.title}</strong> {group.hr && <span className={styles.muted}>{group.hr.teacherName}</span>}
          {isMine && <span className={styles.tag}>내 반</span>}
          <div className={styles.muted}>
            파일 {group.items.length}개{group.students.length > 0 && ` · 학생 ${group.students.length}명`}
          </div>
        </div>
        <Link onClick={() => setOpen(!open)}>{open ? '접기' : '펼치기'}</Link>
      </div>
      {unassigned && <p className={styles.badText}>반을 찾지 못한 파일입니다. 반을 골라 주세요. 고르지 않으면 저장하지 않습니다.</p>}
      {noHr && <p className={styles.badText}>담임 명단에 없는 반입니다. 반을 다시 골라 주세요. 그대로 두면 저장하지 않습니다.</p>}
      {open &&
        group.items.map((i) => (
          <div key={i.id} className={styles.fileRow}>
            <Checkbox checked={selected.has(i.id)} onChange={(_, c) => onToggle(i.id, !!c)} ariaLabel={i.fileName} disabled={locked} />
            <div className={styles.fileMain}>
              <div className={styles.fileName} title={i.source}>
                {i.fileName}
              </div>
              <div className={styles.muted}>
                {i.students.length ? i.students.map(studentText).join(', ') : '학생 미확인'}{' '}
                ·{' '}
                {CHECK_REASONS.indexOf(i.reason) >= 0 ? (
                  <details className={styles.reasonMore}>
                    <summary className={styles.checkText} title="눌러서 이유 보기">
                      ⚠️ {reasonText[i.reason]}
                    </summary>
                    {reasonHelp[i.reason]}
                  </details>
                ) : (
                  reasonText[i.reason]
                )}
              </div>
              {i.note && <div className={styles.muted}>참고: {i.note}</div>}
            </div>
            {bad && (
              <Dropdown
                placeholder="반 고르기"
                options={classOptions}
                selectedKey={unassigned ? UNASSIGNED : undefined}
                onChange={(_, o) => o && onMove(i.id, String(o.key))}
                styles={{ root: { width: 210, maxWidth: '100%' } }}
                disabled={locked}
              />
            )}
            <button type="button" className={styles.chipX} title="이번에 올리지 않기" aria-label={`${i.fileName} 빼기`} disabled={locked} onClick={() => onRemove(i.id)}>
              ✕
            </button>
          </div>
        ))}
    </div>
  );
}

// ---------- 채팅 미리보기 ----------

interface IPreviewClass {
  key: string;
  title: string;
  hr?: IHomeroom;
  sections: { activity: string; description?: string; areas?: string[]; fileCount: number; students: string[]; missing?: string[] }[];
}

/** 반을 정한 파일에 들어 있는 학생(= 제출) */
function submittedIds(items: IPlanItem[]): Set<string> {
  const set = new Set<string>();
  // 그 반으로 올라가는 파일의 그 반 학생만(저장할 때 runPlan과 같은 규칙)
  items.forEach((i) => i.grade && i.cls && i.students.forEach((s) => s.grade === i.grade && s.cls === i.cls && set.add(toStudentId(s))));
  return set;
}

function previewClasses(blocks: IActBlock[], homerooms: IHomeroom[], roster: IStudent[]): IPreviewClass[] {
  const map = new Map<string, IPreviewClass>();
  blocks.forEach((b) => {
    if (!b.plan) return;
    // 미제출 학생을 반별로('10415 홍길동', 알림과 같은 모양)
    const missBy = new Map<string, string[]>();
    effectiveMissing(b.missing || [], submittedIds(b.plan.items)).forEach((id) => {
      const s = roster.find((x) => toStudentId(x) === id);
      const ref = s || refFromId(id);
      if (!ref) return;
      const k = classKey(ref.grade, ref.cls);
      missBy.set(k, [...(missBy.get(k) || []), s ? `${id} ${s.name}` : id]);
    });
    const groups = groupByClass(b.plan.items, homerooms).filter((g) => g.key !== UNASSIGNED);
    missBy.forEach((_, k) => {
      if (groups.some((g) => g.key === k)) return;
      const [gr, c] = k.split('-').map(Number);
      groups.push({ key: k, title: `${gr}학년 ${c}반`, hr: homerooms.find((h) => classKey(h.grade, h.cls) === k), items: [], students: [] });
    });
    groups.forEach((g) => {
      const pc = map.get(g.key) || { key: g.key, title: g.title, hr: g.hr, sections: [] };
      pc.sections.push({
        activity: b.name.trim() || '(활동명)',
        description: b.description,
        areas: b.areas,
        fileCount: g.items.length,
        students: g.students,
        missing: (missBy.get(g.key) || []).sort()
      });
      map.set(g.key, pc);
    });
  });
  return Array.from(map.values()).sort((a, b) => {
    const [ag, ac] = a.key.split('-').map(Number);
    const [bg, bc] = b.key.split('-').map(Number);
    return ag - bg || ac - bc;
  });
}

function ChatPreview({
  blocks,
  homerooms,
  roster,
  uploader,
  myClasses: mine,
  checking = [],
  notify,
  setNotify,
  note,
  setNote,
  disabled,
  appLink
}: {
  blocks: IActBlock[];
  homerooms: IHomeroom[];
  roster: IStudent[];
  uploader: string;
  /** 내가 담임인 반 모두(두 반 담임이면 두 반 다 '보내지 않음') */
  myClasses: IHomeroom[];
  /** 학교 계정 목록을 읽는 중이라 내 반인지 아직 모르는 담임 줄 */
  checking?: IHomeroom[];
  notify: boolean;
  setNotify: (b: boolean) => void;
  note: string;
  setNote: (s: string) => void;
  /** 저장하고 알리는 중(누른 뒤 적은 말은 가지 않으니 막는다) */
  disabled?: boolean;
  appLink?: string;
}): React.ReactElement {
  const [pick, setPick] = React.useState<string | undefined>();
  const classes = previewClasses(blocks, homerooms, roster);
  const isSelf = (x: IPreviewClass): boolean => !!x.hr && mine.some((h) => h.grade === x.hr!.grade && h.cls === x.hr!.cls);
  const isChecking = (x: IPreviewClass): boolean => !!x.hr && checking.some((h) => h.grade === x.hr!.grade && h.cls === x.hr!.cls);
  const targets = classes.filter((x) => !isSelf(x));
  const g = classes.find((x) => x.key === pick) || targets[0] || classes[0];
  return (
    <div className={styles.chatBox}>
      <div className={styles.sectionTitle}>
        <span className={styles.badge}>3</span> 담임 선생님께 알림
      </div>
      <Checkbox
        label={`Teams 채팅으로 알리기 (담임 ${targets.length}명, 반마다 한 통)`}
        checked={notify}
        onChange={(_, c) => setNotify(!!c)}
      />
      {notify && classes.length > 0 && (
        <div className={styles.chatGrid}>
          <div>
            {classes.some(isSelf) && (
              <p className={styles.muted}>선생님 본인 반은 자기 자신에게 채팅을 보낼 수 없어 알림을 보내지 않습니다.</p>
            )}
            {classes.some(isChecking) && <Spinner size={SpinnerSize.small} label="내 반인지 확인 중입니다(학교 계정 목록 읽는 중)." labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '4px 0' } }} />}
            <TextField
              label="함께 보낼 말 (선택)"
              placeholder="예: 생기부 기재 참고 부탁드립니다."
              multiline
              autoAdjustHeight
              value={note}
              disabled={disabled}
              onChange={(_, v) => setNote(v || '')}
            />
            <Dropdown
              label="미리 볼 반"
              options={classes.map((x) => ({ key: x.key, text: `${x.title} ${x.hr ? `(${x.hr.teacherName})` : ''}` }))}
              selectedKey={g?.key}
              onChange={(_, o) => o && setPick(String(o.key))}
              styles={{ root: { marginTop: 8 } }}
            />
          </div>
          {g && (
            <div className={styles.chatBubble}>
              <div className={styles.chatFrom}>
                <span className={styles.avatar}>{shortName(uploader).slice(0, 1)}</span>
                {shortName(uploader)} → {g.hr ? `${g.hr.teacherName} 선생님` : g.title}
                {isSelf(g) && <span className={styles.tag}>보내지 않음</span>}
                {!isSelf(g) && isChecking(g) && <span className={styles.tag}>확인 중</span>}
              </div>
              <div
                // buildChatHtml은 모든 입력을 이스케이프한다
                dangerouslySetInnerHTML={{
                  __html: buildChatHtml({
                    classLabel: g.title,
                    uploader,
                    sections: g.sections.map((s) => ({ ...s, folderUrl: '#' })),
                    note,
                    appLink: appLink ? '#' : undefined
                  })
                }}
              />
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// ---------- 내가 올린 기록 ----------

function HistoryList({
  list,
  onClear,
  onRemove,
  renderWork
}: {
  list: IUploadHistory[];
  /** 팀즈 과제로 보낸 기록에 붙일 '새로 낸 것 확인' */
  renderWork?: (h: IUploadHistory) => React.ReactNode;
  onClear: () => void;
  onRemove: (h: IUploadHistory) => void;
}): React.ReactElement {
  if (!list.length)
    return (
      <div className={styles.empty}>
        <div className={styles.emptyIcon}>🗒️</div>
        <p>아직 올린 기록이 없습니다.</p>
        <p className={styles.muted}>보고서를 올리면 여기에 활동별로 남습니다.</p>
      </div>
    );
  return (
    <>
      {list.map((h) => (
        <details key={h.at + h.activity} className={styles.section}>
          <summary className={styles.histHead}>
            <strong>📄 {h.activity}</strong>
            <span className={styles.muted}>
              {fmtWhen(h.at)} · {h.year}학년도 · {h.classes.length}개 반 · 파일 {h.fileCount}개
              {h.classes.some((c) => c.errors) && ' · ⚠ 문제 있음'}
            </span>
            <button
              type="button"
              className={styles.chipX}
              style={{ marginLeft: 'auto' }}
              title="이 기록 지우기"
              aria-label={`${h.activity} 기록 지우기`}
              onClick={(e) => {
                e.preventDefault();
                onRemove(h);
              }}
            >
              ✕
            </button>
          </summary>
          {h.work && renderWork && renderWork(h)}
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>담임</th>
                  <th>파일</th>
                  <th>학생</th>
                  <th>알림</th>
                  <th>폴더</th>
                </tr>
              </thead>
              <tbody>
                {h.classes.map((c) => (
                  <tr key={`${c.grade}-${c.cls}`} className={c.errors ? styles.bad : undefined}>
                    <td>
                      {c.grade}학년 {c.cls}반
                    </td>
                    <td>{c.teacher || '-'}</td>
                    <td>{c.uploaded}개</td>
                    <td>{c.students}명</td>
                    <td>{notifyText(c.notified, true)}</td>
                    <td>
                      {c.folderUrl ? (
                        <ExternalFluentLink href={c.folderUrl}>
                          열기
                        </ExternalFluentLink>
                      ) : (
                        '-'
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </details>
      ))}
      <p className={styles.muted}>
        기록은 내 설정에 저장되어 다른 기기에서도 보입니다(최근 50건). 하나씩 지우려면 오른쪽 ✕, 전부 지우려면 <Link onClick={onClear}>기록 모두 지우기</Link>
      </p>
    </>
  );
}

function LogBox({ log }: { log: LogLine[] }): React.ReactElement {
  const errors = log.filter((x) => x.l === 'error' || x.l === 'warn').length;
  return (
    <details className={styles.section} open={errors > 0}>
      <summary className={styles.muted}>
        자세한 처리 기록 ({log.length}줄{errors ? `, 문제 ${errors}건` : ''})
      </summary>
      <div className={styles.log}>
        {log.map((x, i) => (
          <div key={i} className={(styles as unknown as Record<string, string>)[x.l] || ''}>
            {x.t}
          </div>
        ))}
      </div>
    </details>
  );
}
