import { friendlyError } from './graph';
import { allNames } from './classify';
import { CLAIM_FRESH_MIN, claimFreeAt, stuckItem } from './dutyRemind';
import { examTitle } from './examProctor';
import { EXAM_CHANNEL_KEY, ExamSender, IExamItem, IExamSentUntidy, IExamUnsure, busyUntilLabel, dueSoon, madeNewRow, recheckDay, replaceOldRows, stuckSentNow } from './examSend';
import { REMIND_LOG_TITLE } from './remindLog';

/**
 * 시험 감독 화면에서 확인 창의 '보내기'를 누른 뒤 하는 일(R17C-3: ExamView에서 빼어 두 화면·다시 누르기를 동작으로 시험).
 * 이 날 줄을 다시 읽어 다시 세고(R16C-1), 분·채널마다 옛 예약을 잡아 새 일(예약 걸기·지금 보내기)로 바꾼 뒤, 나머지 옛 예약을 지우고
 * 결과 글을 만든다. 화면(파일 올리기·권한 받기·확인 창)은 ExamView에 남는다
 */

export type ExamWhen = 'morning' | 'now' | 'none';

/** 이번에 하는 쪽(개인 채팅·채널)의 옛 예약인지. '보내지 않기'·'올리지 않기'로 둔 쪽의 예약은 지우지 않는다(R5D-1) */
export const examSideOn = (x: IExamItem, personal: ExamWhen, chWhen: ExamWhen): boolean => (x.channel ? chWhen : personal) !== 'none';

/** 경고 한 줄에 적는 이름 수(넘으면 ' 외 n건', R15U-11) */
export const NAME_MAX = 10;

/** 이 일에 쓰는 저장소 부분(시험에서 진짜 ExamSender + 가짜 목록을 넣음) */
export type IExamRunSender = Pick<
  ExamSender,
  'itemsOn' | 'ownClaims' | 'actedClaims' | 'claim' | 'release' | 'remove' | 'markSentNow' | 'markActed' | 'add' | 'cancel' | 'markUnsure' | 'unsureOn' | 'markSentUntidy' | 'sentUntidyOn'
>;

/** 앞서 이 화면에서 결과를 모르게 끝나 이번에 건너뛰는 곳 하나(R18C-1·R18U-3) */
export interface IExamSelfSkip {
  /** 감독 칸 이름(채널은 '채널 게시') */
  name: string;
  channel: boolean;
  /** 앞서 한 일: 지금 보내기(게시)인지 시험 날 아침 예약인지(할 일 안내가 다름) */
  how: 'now' | 'morning';
  /** 앞서 '그대로 두고 새로 더 걸기'로 했음(아침 예약: 이전 예약도 '예약 중'으로 남고, 다시 걸 때도 같은 방법, R19U-2) */
  keep?: boolean;
}

/** 시험 날 아침 예약이 걸렸는지 볼 곳(R19U-2): 그분·채널의 '예약 중' 줄 가운데 '메시지 보기'가 이번 내용인 줄(뒤에 '이 있으면' 등을 붙여 씀) */
const morningLook = (whose: string): string =>
  `아래 ‘${REMIND_LOG_TITLE}’에서 ‘🔄 새로 고침’을 누른 뒤 ${whose} ‘예약 중’ 줄 가운데 ‘메시지 보기’가 이번 내용인 줄`;
/** '그대로 두고 새로 더 걸기'였으면 이전 예약도 '예약 중'으로 남아 있어 새 줄과 섞여 보인다(R19U-2) */
const KEEP_LOOK = '(그대로 두고 새로 더 걸기라 이전 예약도 ‘예약 중’으로 남아 있으니 내용으로 가려 보세요)';
/** 아침 예약을 다시 거는 방법(R19U-2): 처음 고른 방법 그대로(그대로 두고 새로 더 걸기였으면 남겨 둔 예약을 지우지 않게) */
const morningAgain = (keep: boolean): string =>
  keep
    ? '같은 ‘그대로 두고 새로 더 걸기’로 다시 걸어 주세요(‘지우고 새로 걸기’는 남겨 둔 이전 예약까지 지움)'
    : '‘지우고 새로 걸기’로 다시 걸어 주세요(그대로 두고 새로 더 걸기면 두 벌이 될 수 있음)';

/**
 * 앞서 이 화면에서 보냈는지(걸었는지) 확인하지 못해 이번에 건너뛰는 곳의 안내(R18U-3). 무엇을 했는지에 따라 할 일이 다르다.
 *  - 개인 지금 보내기: 받는 분께 받았는지 확인
 *  - 시험 날 아침 예약(개인·채널): 아직 받을 것이 없으니 기록에서 '예약 중' 줄 가운데 이번 내용인 줄을 확인. 다시 걸 때는 처음 고른 방법 그대로
 *    ('지우고 새로 걸기'면 한 벌로 바뀜, '그대로 두고 새로 더 걸기'면 이전 예약도 '예약 중'으로 남아 있고 남겨 둔 예약을 지우지 않게, R19U-2)
 *  - 채널 지금 게시: 채널과 기록을 확인
 * until = 다시 해도 되는 시각('HH:mm'). 없으면(확인 창) '잠시 뒤'. done = 결과 글('않았습니다')인지 확인 창('않습니다')인지.
 * 확인 창에서도 '받지 못했으면'·'올라가지 않았으면' 조건을 남긴다(R19U-3: 받았어도 다시 보내라는 뜻으로 읽히지 않게)
 */
export function selfSkipText(list: IExamSelfSkip[], until: string | undefined, done: boolean): string[] {
  const out: string[] = [];
  const names = (xs: IExamSelfSkip[]): string => allNames(xs.map((x) => x.name), '곳', NAME_MAX);
  const did = done ? '않았습니다' : '않습니다';
  const after = (what: string): string => (until ? `${until}이 지난 뒤 ${what}` : `잠시 뒤 ${what}`);
  const now = list.filter((x) => !x.channel && x.how === 'now');
  const morning = list.filter((x) => x.how === 'morning');
  const chNow = list.filter((x) => x.channel && x.how === 'now');
  if (now.length)
    out.push(
      `앞서 이 화면에서 보냈는지 확인하지 못한 분(${names(now)})께는 두 번 가지 않게 이번에 보내거나 걸지 ${did}. 받는 분께 받았는지 먼저 확인하고, 받지 못했으면 ${after(
        '다시 보내 주세요'
      )}.`
    );
  for (const keep of [false, true]) {
    const m = morning.filter((x) => !!x.keep === keep);
    if (m.length)
      out.push(
        `앞서 이 화면에서 시험 날 아침 예약이 걸렸는지 확인하지 못한 곳(${names(m)})은 두 번 걸리지 않게 이번에 보내거나 걸지 ${did}. ` +
          `${morningLook('그곳')}이 있으면 다시 걸지 않아도 됩니다${keep ? KEEP_LOOK : ''}` +
          (done ? `. ${keep ? '없으면' : '없거나 내용을 고치려면'} ${after(morningAgain(keep))}.` : '.')
      );
  }
  if (chNow.length)
    out.push(
      `앞서 이 화면에서 채널 게시가 올라갔는지 확인하지 못해 두 번 올라가지 않게 이번 채널 게시는 하지 ${did}. 채널과 아래 ‘${REMIND_LOG_TITLE}’을 확인하고, 올라가지 않았으면 ${after(
        '다시 올려 주세요'
      )}.`
    );
  return out;
}

/** 앞서 이 화면에서 이미 지금 보냈는데(게시했는데) 옛 예약 정리만 못 해 이번에 건너뛰는 곳 하나 */
export interface IExamSentSkip {
  /** 감독 칸 이름(채널은 '채널 게시') */
  name: string;
  channel: boolean;
}

/**
 * 앞서 이 화면에서 이미 지금 보냈는데(채널에 올렸는데) 옛 예약 정리('보냄' 적기)만 못 해 이번에 건너뛰는 곳의 안내.
 * 보낸 것은 확실하니 '보냈는지 모름'·'받는 분께 확인'이 아니라, 남은 옛 예약('확인 필요' 줄)을 기록에서 확인해 지우라고 한다.
 * 건너뛰는 것은 이번 누름이 지금 바로 보내기(올리기)일 때뿐이다(R19C-1: 시험 날 예약은 다른 안내라 그대로 걸림).
 * done = 결과 글('않았습니다')인지 확인 창('않습니다')인지
 */
export function sentSkipText(list: IExamSentSkip[], done: boolean): string[] {
  const out: string[] = [];
  const did = done ? '않았습니다' : '않습니다';
  const people = list.filter((x) => !x.channel);
  const tidyAsk = (whose: string): string =>
    `옛 예약 정리(‘보냄’ 적기)만 못 했으니 아래 ‘${REMIND_LOG_TITLE}’에서 ${whose} ‘확인 필요’ 줄을 확인해 지워 주세요(그 줄은 다시 보내지 마세요).`;
  if (people.length)
    out.push(
      `앞서 이 화면에서 이미 보낸 분(${allNames(
        people.map((x) => x.name),
        '곳',
        NAME_MAX
      )})께는 두 번 가지 않게 이번에 지금 보내지 ${did}(이 화면에서는 그날 다시 ‘지금 바로 보내기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음). ${tidyAsk(
        '그분의'
      )} 고친 안내를 꼭 다시 보내야 하면 그 줄을 지운 뒤 화면을 다시 열어 보내 주세요.`
    );
  if (list.some((x) => x.channel))
    out.push(
      `앞서 이 화면에서 이미 채널에 올렸으니 두 번 올라가지 않게 이번 채널 게시는 하지 ${did}(이 화면에서는 그날 다시 ‘지금 바로 올리기’로 눌러도 건너뜀. ‘시험 날 예약’은 그대로 걸 수 있음). ${tidyAsk(
        '채널의'
      )} 고친 글을 꼭 다시 올려야 하면 그 줄을 지운 뒤 화면을 다시 열어 올려 주세요.`
    );
  return out;
}

/** 개인 채팅 받는 분(계정을 찾은 분만) */
export interface IExamRunPerson {
  /** 감독 칸 이름 */
  name: string;
  /** 계정 id(지금 보내기) */
  id: string;
  email: string;
  /** 이 분께 갈 안내 */
  html: string;
}

/** 채널 게시(채널을 정했고 감독배정표 파일을 올렸을 때만) */
export interface IExamChannelRun {
  /** 예약 줄 제목·받는 곳(아침 예약이 결과 모름일 때 걸렸는지 확인) */
  title: string;
  to: string;
  /**
   * 개인 수(n)를 받아 새 일을 만든다. html = 지금 게시가 올릴 글(옛 예약을 '보냄'으로 남길 때 메시지 칸에 적음, R17U-5).
   * warn에 이미지 줄임 같은 경고를 더할 수 있다
   */
  make: (n: number, warn: string[]) => Promise<{ act: () => Promise<void>; html?: string }>;
}

export interface IExamRunInput {
  date: string;
  personal: ExamWhen;
  chWhen: ExamWhen;
  /** 같은 날 옛 예약을 지우고 새로 걸지 */
  replaceOld: boolean;
  personalTime: string;
  /** 목록 Sender 칸(보낸 담당자 이름) */
  senderName: string;
  /** 나(지금 보내기는 나에게 보내지 않음, D-38) */
  meId: string;
  people: IExamRunPerson[];
  /** 확인 창 전에 읽은 이 날 줄·그 가운데 보내기 전 줄 */
  first: IExamItem[];
  firstOld: IExamItem[];
  channel?: IExamChannelRun;
  /** 감독배정표 파일을 채널에 올렸는지(다시 읽기 실패 글) */
  uploaded: boolean;
  /** 앞 단계(파일 링크·권한)의 경고 */
  warn: string[];
  /** 계정을 못 찾은 분, 같은 이름이 여럿이라 못 보낸 분 */
  noAccount: string[];
  twins: string[];
}

export interface IExamRunDeps {
  sender: IExamRunSender;
  /** 개인 채팅 지금 보내기(graph.sendOneOnOne(나, 받는 분, html)) */
  sendChat: (toId: string, html: string) => Promise<void>;
  /** 서버 시각(serverNowOf(graph), R16F-2) */
  serverNow: () => Date;
  /** 서버 − PC 시계 차이(clockSkewOf(graph)) */
  skew: () => number | undefined;
  /** 옛 예약 줄이 누구 것인지(examRowWho) */
  whoOf: (x: IExamItem) => string;
}

export interface IExamRunResult {
  ok: boolean;
  text: string;
  /** 보낸(건) 개인 수 */
  n: number;
  /** 다시 읽기에 실패해 아무것도 하지 않음(사용 기록·기록 다시 읽기 안 함) */
  stopped?: boolean;
  /** 이번 안내가 아직 못 간(못 간 듯한) 분·채널이 있음. 계정을 못 찾은 분이나 파일 권한 안내뿐이면 아님(ok는 이때도 false) */
  left?: boolean;
}

/** 줄들이 더는 '바꾸는 중'이 아닌 가장 늦은 때(서버 ms). 고친 때를 모르면 지금 + 15분 */
const freeAtOf = (rows: IExamItem[], now: number): number => Math.max(now, ...rows.map((x) => claimFreeAt(x) || now + CLAIM_FRESH_MIN * 60000));

export async function runExamSend(d: IExamRunDeps, o: IExamRunInput): Promise<IExamRunResult> {
  const { sender } = d;
  const { date, personal, chWhen, replaceOld } = o;
  const warn = o.warn.slice();
  // R16C-1·R16F-1: 확인 창을 보는 사이 다른 화면이 같은 옛 예약을 바꿔 끝냈을 수 있다. '보내기'를 누른 뒤 이 날 줄을 다시 읽어
  // 옛 예약·바꾸는 중을 다시 센다(recheckDay). 다시 읽지 못하면 아무것도 보내거나 걸지 않는다
  let re: Awaited<ReturnType<typeof recheckDay>>;
  try {
    re = await recheckDay(sender, date, o.first, o.firstOld, d.serverNow());
  } catch (e) {
    return {
      ok: false,
      n: 0,
      stopped: true,
      text: `이 날 걸어 둔 감독 예약을 다시 읽지 못해 멈췄습니다(${friendlyError(e)}). 같은 알림이 두 번 가지 않게 아무것도 보내거나 걸지 않았습니다${
        o.uploaded ? '(감독배정표 파일은 채널에 올렸습니다)' : ''
      }. 잠시 뒤 다시 해 주세요.`
    };
  }
  /** 다시 센 옛 예약(처음 읽은 줄 가운데 그사이 바뀐 줄도 넣어 잡기로 가림) */
  const old = re.old;
  const dayItems = re.day;
  /** 처음 읽은 줄과 다시 읽은 줄 모두(이 밖의 같은 제목·받는 곳 줄이 새로 걸린 줄) */
  const knownIds = re.knownIds;
  const busy = re.busy;
  /**
   * 이 화면이 앞서 잡아 새 일을 했거나 했을 수 있는데 마무리를 확인하지 못한 줄(R17C-1). '다른 화면이 바꾸는 중'처럼 15분 동안 건너뛰되
   * 글은 따로(이 화면에서 보냈는지 모름 → 받는 분께 먼저 확인)
   */
  const acted = sender.actedClaims();
  const selfOnly = (rows: IExamItem[]): boolean => rows.length > 0 && rows.every((x) => acted.indexOf(x.id) >= 0);
  const busyRowsOf = (mail?: string): IExamItem[] => busy.rows.filter((x) => (mail ? !x.channel && x.to.toLowerCase() === mail : x.channel));
  const oldOf = (mail?: string): IExamItem[] => old.filter((x) => (mail ? !x.channel && x.to.toLowerCase() === mail : x.channel));
  // 옛 예약 가운데 이번에 잡아 바꿀 줄(R12C-5): 바꿔 걸기면 받는 분·채널의 보내기 전 줄 모두, 아니면 지금 보내기가 대신할 곧 갈 줄만
  const claimOf = (rows: IExamItem[], when: ExamWhen): IExamItem[] =>
    replaceOld ? rows : when === 'now' ? rows.filter((x) => dueSoon(x, d.serverNow())) : [];
  let n = 0;
  let self = false;
  /** 지금 바로 보내기로 방금 받은 분(이메일) → 간 안내(R17U-5) */
  const sentNow: { [mail: string]: string } = {};
  let channelNow: string | undefined;
  const failed: string[] = [];
  /** 그사이 흐름이 옛 예약을 먼저 보내 이번에 보내지 않은 분(두 번 가지 않게, R12C-5) */
  const raced: string[] = [];
  /** 지금 보내기로 바꾸다 멈춰 '확인 필요'로 남은 옛 예약 수(개인. 내 옛 예약 지우기 실패 포함) */
  let stuckOld = 0;
  /**
   * 시험 날 아침 예약(개인·채널)으로 바꾸려다 되돌리지 못한 옛 예약 수(R19U-1: 아침 전이라 받는 분께 물을 것이 없음 — 기록에서 확인하고 다시 걸기),
   * 채널 지금 게시로 바꾸다 멈춘 채널 옛 예약 수(채널에는 받는 분이 없음)
   */
  let stuckMorning = 0;
  let stuckCh = 0;
  /**
   * 새 일의 결과를 모르게 끝나 '확인 필요'로 남긴 개인 옛 예약 수(R19U-1). 바꾸다 멈춘 줄 글(받는 분께 확인)과 따로, 그 결과 모름 글에 붙인다
   * (같은 받는 곳에 할 일이 둘로 나뉘어 서로 다른 말을 하지 않게)
   */
  let unsureHeld = 0;
  /** 새로 못 건(보내지 못한) 분의, 되돌려 그대로 둔 옛 예약 수 */
  let keptOld = 0;
  /** 이번에 잡아 바꾼(또는 되돌린·건너뛴) 옛 예약. 나머지만 아래에서 지운다 */
  const handled: string[] = [];
  /** 연결이 끊기거나 시간이 넘어 보냈는지(걸렸는지) 알 수 없는 분(R13C-3: 두 번 가지 않게 옛 예약을 되돌리지 않음) */
  const unsure: string[] = [];
  /**
   * 시간 초과 뒤 새 예약이 실제로 걸렸는지 다시 읽어 본다(이 날 처음 읽은 줄이 아닌, 같은 제목·받는 곳 줄).
   * 그사이 자동 보내기가 그 새 줄을 이미 보냈어도 걸린 것이다(R14C-3: '안 걸림'으로 보면 옛 예약을 되돌려 두 번 감)
   */
  const madeNew = (title: string, to: string): (() => Promise<boolean>) => async (): Promise<boolean> =>
    madeNewRow(await sender.itemsOn(date), knownIds, title, to);
  /** 잡으려던 옛 예약이 없어졌을 때 그사이 다른 화면이 그 분·채널에 새 줄을 걸었는지(R16C-1·R16F-1) */
  const otherMade = async (x: IExamItem): Promise<boolean> => madeNewRow(await sender.itemsOn(date), knownIds, x.title, x.to);
  /** 다른 화면이 같은 옛 예약을 바꾸는 중이라 이번에 하지 않은 분(R14C-1) */
  const busyNames: string[] = [];
  /** 앞서 이 화면에서 보냈는지(걸었는지) 확인하지 못해 이번에 하지 않은 곳(R17C-1·R18C-1)과 그 잡힌 줄 */
  const selfSkips: IExamSelfSkip[] = [];
  const selfRows: IExamItem[] = [];
  /**
   * 이 화면에서 결과를 모르게 끝난 지 15분이 지나지 않은 받는 곳(R18C-1). 잡은 옛 예약이 없어도(그 날 처음 지금 보내기,
   * 그대로 두고 새로 더 걸기, 채널 옛 예약 없음) 다시 누르면 두 번 갈 수 있어 건너뛴다
   */
  const unsureNow: IExamUnsure[] = sender.unsureOn(date, d.serverNow().getTime());
  const unsureOf = (to: string): IExamUnsure | undefined => unsureNow.find((u) => u.to === to);
  /** 이번에 결과를 모르게 끝난 때(서버 ms): 다시 해도 되는 시각 안내 */
  let unsureAt = 0;
  /**
   * 앞서 이 화면에서 이미 지금 보냈는데(채널에 올렸는데) 옛 예약 정리만 못 한 받는 곳(R18C-3 합치기). 그 옛 예약은 잡힌 채라 다시 읽어도
   * 막을 줄이 없어, 그대로 두면 같은 화면에서 다시 누를 때 두 번 간다. 이 화면에서는 그날 다시 지금 보내기(올리기)로 누를 때 건너뛴다
   * (아침 예약을 바꿔 걸다 정리만 못 한 곳은 다시 걸면 한 벌로 바뀌어 기억하지 않고, 지금 보낸 뒤 시험 날 아침 예약을 거는 것도 막지 않음, R19C-1)
   */
  const sentBefore: IExamSentUntidy[] = sender.sentUntidyOn(date);
  const sentBeforeOf = (to: string): boolean => sentBefore.some((x) => x.to === to);
  const sentSkips: IExamSentSkip[] = [];
  /** 새 안내는 갔는데(걸렸는데) 옛 예약 정리만 못 한 곳(R18C-3: '보냈는지 모름'이 아님) */
  const tidy: { name: string; how: 'now' | 'morning'; n: number }[] = [];
  /** 잡으려던 옛 예약이 그사이 3번 실패로 멈춘 줄(R18C-2): 지금 보낸 곳이면 아래에서 '보냄'으로 바꾼다 */
  const stuckSeen: IExamItem[] = [];
  /** 잡기가 '바꾸는 중'(412)으로 끝난 곳이 있음: 끝날 때를 몰라 지금부터 15분으로 알린다(R16U-3) */
  let busyLate = false;
  /** 확인 창을 보는 사이 다른 화면이 새 안내를 걸어 이번에 하지 않은 곳(R16C-1·R16F-1) */
  const otherNames: string[] = [];
  const whoOf = d.whoOf;
  let channelDone = chWhen === 'none';
  if (personal !== 'none')
    for (const t of o.people) {
      const mail = t.email.toLowerCase();
      const bRows = busyRowsOf(mail);
      // 앞서 이 화면에서 이 분께 이미 지금 보냈고 옛 예약 정리만 못 함: 두 번 가지 않게 그날 이 화면에서는 다시 지금 보내지 않는다.
      // 시험 날 아침 예약은 지금 보낸 것과 다른 안내라 막지 않는다(R19C-1: 남은 옛 줄은 잡힌 채라 old·busy에 들지 않아 새 예약 한 벌만 생김)
      if (personal === 'now' && sentBeforeOf(mail)) {
        sentSkips.push({ name: t.name, channel: false });
        oldOf(mail).forEach((x) => handled.push(x.id));
        continue;
      }
      // 앞서 이 화면에서 이 분께 보냈는지(걸었는지) 모름(R18C-1): 잡은 줄이 없어도 15분 동안 이번에 보내거나 걸지 않는다
      const u = unsureOf(mail);
      if (u) {
        selfSkips.push({ name: t.name, channel: false, how: u.how, ...(u.keep ? { keep: true } : {}) });
        selfRows.push(...bRows);
        oldOf(mail).forEach((x) => handled.push(x.id));
        continue;
      }
      // 다른 화면이(또는 앞서 이 화면이 보냈는지 모르게) 이 분의 옛 예약을 바꾸는 중(R15F-1·R17C-1): 이번에 보내거나 걸지 않는다
      if (bRows.length) {
        if (selfOnly(bRows)) {
          selfSkips.push({ name: t.name, channel: false, how: 'now' });
          selfRows.push(...bRows);
        } else busyNames.push(t.name);
        // 이 분의 잡히지 않은 옛 예약도 아래 '나머지 지우기'에서 건드리지 않는다(새로 걸지 않았으니 지우면 알림이 사라짐)
        oldOf(mail).forEach((x) => handled.push(x.id));
        continue;
      }
      // 나 자신에게는 지금 보내지 않는다(보낸 수에 넣지 않고 따로 적음, D-38). 바꿔 걸기면 내 옛 예약은 지운다
      const mine = personal === 'now' && t.id === o.meId;
      const rows = mine ? (replaceOld ? oldOf(mail) : []) : claimOf(oldOf(mail), personal);
      rows.forEach((x) => handled.push(x.id));
      const res = await replaceOldRows(
        sender,
        rows,
        async () => {
          if (personal === 'morning')
            await sender.add(
              { Title: examTitle(date, t.email), NotifyDate: date, ToEmail: t.email, Message: t.html, Sent: false, Sender: o.senderName },
              o.personalTime
            );
          else if (!mine) await d.sendChat(t.id, t.html);
        },
        // 바꿔 걸기의 옛 예약은 지운다. 다만 지금 보내기가 대신한 옛 예약은 '보냄'으로 남긴다(R16F-1: 확인 창을 띄워 둔 다른 화면이
        // 그 옛 예약을 잡으려 하면 '보냄'으로 보여 두 번 보내지 않음). 내 옛 예약(나에게는 보내지 않음)은 지운다
        replaceOld && (personal === 'morning' || mine) ? 'delete' : 'sent',
        d.serverNow(),
        personal === 'morning' ? madeNew(examTitle(date, t.email), t.email) : undefined,
        otherMade,
        // R17F-1: 그사이 옛 예약 하나가 먼저 나가 새 일을 하지 않으면, 잡은 다른 옛 예약은 사용자가 고른 대로(지우고 새로 걸기면 지움).
        // R17U-5: '보냄'으로 남기는 옛 예약의 메시지 칸에는 이번에 간 새 안내를 적는다
        { racedDrop: replaceOld, ...(mine ? {} : { sentMessage: t.html }) }
      );
      // R19U-1: 결과 모름으로 남긴 옛 예약(res.unknown)은 바꾸다 멈춘 줄 글에 세지 않고 결과 모름 글에 붙인다
      if (personal === 'morning') stuckMorning += res.unreleased;
      else stuckOld += res.unreleased;
      unsureHeld += res.unknown;
      if (res.stuck) stuckSeen.push(...res.stuck);
      if (res.unknownAct) {
        unsure.push(t.name);
        // R18C-1: 잡은 옛 예약이 없어도 같은 화면에서 다시 누르면 15분 동안 건너뛴다(R19U-2: 고른 방법도 기억해 다시 걸 방법을 맞춤)
        const at = d.serverNow().getTime();
        sender.markUnsure(date, mail, at, personal === 'morning' ? 'morning' : 'now', !replaceOld);
        unsureAt = Math.max(unsureAt, at);
        continue;
      }
      if (res.busy) {
        busyNames.push(t.name);
        busyLate = true;
        continue;
      }
      if (res.otherNew) {
        otherNames.push(t.name);
        continue;
      }
      if (res.raced) {
        raced.push(t.name);
        continue;
      }
      if (!res.ok) {
        failed.push(t.name);
        keptOld += rows.length - res.unreleased;
        continue;
      }
      // R18C-3: 새 안내는 갔고(걸렸고) 옛 예약 정리만 못 함. 받은 분 수에 넣고 따로 알린다
      // (나 자신에게는 지금 보내지 않으니 내 옛 예약 지우기만 못 한 것은 예전처럼 '바꾸다 멈춤'으로 센다)
      if (res.unfinished && mine && personal === 'now') stuckOld += res.unfinished;
      else if (res.unfinished) {
        tidy.push({ name: t.name, how: personal === 'morning' ? 'morning' : 'now', n: res.unfinished });
        // 지금 보낸 분: 남은 옛 예약은 잡힌 채라 다시 누를 때 막을 줄이 없다. 이 화면에서는 그날 다시 지금 보내지 않게 기억한다
        // (아침 예약은 다시 걸면 앞서 건 새 예약을 잡아 바꿔 한 벌만 남으니 기억하지 않음. 지금 보낸 뒤 아침 예약을 거는 것도 막지 않음, R19C-1)
        if (personal === 'now') sender.markSentUntidy(date, mail, d.serverNow().getTime());
      }
      if (mine) {
        self = true;
        continue;
      }
      if (personal === 'now') sentNow[mail] = t.html;
      n++;
    }
  const chBusy = busyRowsOf();
  const chU = unsureOf(EXAM_CHANNEL_KEY);
  if (chWhen === 'now' && o.channel && sentBeforeOf(EXAM_CHANNEL_KEY)) {
    // 앞서 이 화면에서 이미 채널에 올렸고 옛 예약 정리만 못 함: 두 번 올라가지 않게 그날 이 화면에서는 다시 지금 올리지 않는다. 채널 옛 예약도 건드리지 않음.
    // 시험 날 아침 게시 예약은 막지 않는다(R19C-1)
    sentSkips.push({ name: '채널 게시', channel: true });
    channelDone = false;
  } else if (chWhen !== 'none' && o.channel && chU) {
    // 앞서 이 화면의 채널 게시가 올라갔는지(예약됐는지) 모름(R18C-1): 잡은 줄이 없어도 15분 동안 하지 않는다. 채널 옛 예약도 건드리지 않음
    selfSkips.push({ name: '채널 게시', channel: true, how: chU.how, ...(chU.keep ? { keep: true } : {}) });
    selfRows.push(...chBusy);
    channelDone = false;
  } else if (chWhen !== 'none' && o.channel && chBusy.length) {
    // 다른 화면이(또는 앞서 이 화면이) 채널 옛 예약을 바꾸는 중(R15F-1·R17C-1): 이번 채널 게시는 하지 않는다. 채널 옛 예약은 아래에서도 건드리지 않음
    if (selfOnly(chBusy)) {
      selfSkips.push({ name: '채널 게시', channel: true, how: 'now' });
      selfRows.push(...chBusy);
    } else busyNames.push('채널 게시');
    channelDone = false;
  } else if (chWhen !== 'none' && o.channel) {
    const ch = o.channel;
    const made = await ch.make(n, warn);
    const rows = claimOf(oldOf(), chWhen);
    rows.forEach((x) => handled.push(x.id));
    const chVerify = chWhen === 'morning' ? madeNew(ch.title, ch.to) : undefined;
    const res = await replaceOldRows(sender, rows, made.act, replaceOld && chWhen === 'morning' ? 'delete' : 'sent', d.serverNow(), chVerify, otherMade, {
      racedDrop: replaceOld,
      ...(made.html !== undefined ? { sentMessage: made.html } : {})
    });
    // R19U-1: 채널에는 받는 분이 없고, 아침 예약은 아직 갈 것이 없다. 결과 모름으로 남긴 줄(res.unknown)은 아래 결과 모름 글에 붙인다
    if (chWhen === 'morning') stuckMorning += res.unreleased;
    else stuckCh += res.unreleased;
    if (res.stuck) stuckSeen.push(...res.stuck);
    if (res.ok) {
      channelDone = true;
      if (chWhen === 'now') channelNow = made.html || '';
      if (res.unfinished) {
        tidy.push({ name: '채널 게시', how: chWhen === 'morning' ? 'morning' : 'now', n: res.unfinished });
        if (chWhen === 'now') sender.markSentUntidy(date, EXAM_CHANNEL_KEY, d.serverNow().getTime());
      }
    } else if (res.unknownAct) {
      // R18C-1: 같은 화면에서 다시 눌러도 15분 동안 채널 게시를 하지 않는다
      const at = d.serverNow().getTime();
      sender.markUnsure(date, EXAM_CHANNEL_KEY, at, chWhen === 'morning' ? 'morning' : 'now', !replaceOld);
      const until = busyUntilLabel(at + CLAIM_FRESH_MIN * 60000, d.skew());
      warn.push(
        chWhen === 'morning'
          ? `채널 게시 예약이 연결이 끊기거나 시간이 넘어 걸렸는지 알 수 없습니다(${friendlyError(res.error)}). 두 번 걸리지 않게 다시 하지 않았으니 ${morningLook('채널')}이 있는지 확인해 주세요${
              replaceOld ? '' : KEEP_LOOK
            }. 같은 화면에서 다시 눌러도 ${until}까지는 채널 게시를 걸지 않으니, 없으면 그 뒤 ${morningAgain(!replaceOld)}.` +
              (res.unknown ? ` 채널 이전 예약 ${res.unknown}건은 '확인 필요'로 남아 자동으로 가지 않으니 확인한 뒤 지워 주세요.` : '')
          : `채널 게시가 연결이 끊기거나 시간이 넘어 올라갔는지 알 수 없습니다(${friendlyError(res.error)}). 두 번 올라가지 않게 다시 하지 않았으니 채널과 아래 ‘${REMIND_LOG_TITLE}’을 확인해 주세요${
              res.unknown ? `(채널 이전 예약 ${res.unknown}건은 '확인 필요'로 남김)` : ''
            }. 같은 화면에서 다시 눌러도 ${until}까지는 채널에 올리지 않습니다.`
      );
    } else if (res.busy) {
      busyNames.push('채널 게시');
      busyLate = true;
    } else if (res.otherNew) otherNames.push('채널 게시');
    else if (res.raced)
      warn.push('그사이 자동 보내기나 다른 화면이 채널 옛 예약을 먼저 올려, 두 번 가지 않게 이번 채널 게시는 하지 않았습니다(내용이 바뀌었으면 다시 해 주세요).');
    else
      warn.push(
        // R16C-2: 되돌리지 못한 옛 예약은 '그대로'가 아니다(아래 '확인 필요' 안내)
        `채널 게시를 하지 못했습니다(${friendlyError(res.error)}). ${res.unreleased ? "채널의 이전 예약은 되돌렸는지 확인하지 못했습니다(아래 '확인 필요' 안내)." : '채널의 이전 예약은 그대로 두었습니다.'}`
      );
    // 채널이 끝나지 않았으면 아래 '나머지 지우기'에서 채널 옛 예약을 건드리지 않는다
    if (!res.ok) channelDone = false;
  }
  // 바꿔 걸기: 위에서 잡지 않은 나머지 옛 예약(이번에 보내지 않은 분 등)은 새 예약·보내기가 된 뒤에 지운다.
  // 읽은 판(If-Match)을 걸어, 그사이 흐름이 보낸 줄은 보낸 기록으로 남긴다(R12C-10). 채널을 못 올렸으면 채널 옛 예약은 그대로.
  // 이번에 하지 않는 쪽(채널만 올릴 때의 개인 예약, 개인만 걸 때의 채널 예약)은 새로 거는 것이 없으니 건드리지 않는다(R5D-1)
  if (replaceOld) {
    const notRemoved: string[] = [];
    /** 지우려 했는데 그사이 자동 보내기가 먼저 보낸 이전 예약(받는 분 이름, R14U-7) */
    const sentOld: string[] = [];
    /** 다른 화면이 바꾸는 중이라 지우지 못한 이전 예약(잡힌 줄: 자동 보내기는 보내지 않음, R14C-10) */
    const busyOld: string[] = [];
    /** 지웠는지 확인하지 못한 이전 예약(결과를 모르는 실패가 이어짐·다시 읽기 실패, R15U-5) */
    const unreadOld: string[] = [];
    for (const x of old) {
      if (handled.indexOf(x.id) >= 0 || !examSideOn(x, personal, chWhen) || (x.channel && !channelDone)) continue;
      try {
        // 412면 다시 읽어 보냈는지·아직 안 갔는지(실패 횟수만 올라감) 가리고, 안 갔고 내용이 그대로면 새 판으로 다시 지운다(R13C-1·R14C-2).
        // 시각이 비면 07:30(R15C-5: 그사이 다른 화면이 다시 보내기로 시각을 바꾼 줄은 지우지 않음)
        const r = await sender.cancel(x.id, x.etag, { ...x, time: x.time || '07:30' });
        if (r === 'sent') sentOld.push(whoOf(x));
        else if (r === 'busy') busyOld.push(whoOf(x));
        else if (r === 'changed') notRemoved.push(whoOf(x));
        else if (r === 'unread') unreadOld.push(whoOf(x));
      } catch {
        unreadOld.push(whoOf(x));
      }
    }
    if (sentOld.length)
      warn.push(
        `이전 예약(${allNames(sentOld, '건', NAME_MAX)})은 그사이 자동 보내기가 먼저 보내 지우지 못했습니다. 이번에 빠진 분께 이전 안내가 갔을 수 있으니 확인해 주세요.`
      );
    if (notRemoved.length)
      warn.push(`이전 예약(${allNames(notRemoved, '건', NAME_MAX)})은 그사이 바뀌어 지우지 못했습니다(아직 갈 수 있음). 아래 ‘${REMIND_LOG_TITLE}’에서 확인하고 지워 주세요.`);
    if (unreadOld.length)
      warn.push(
        `이전 예약(${allNames(unreadOld, '건', NAME_MAX)})은 지웠는지 확인하지 못했습니다. 아래 ‘${REMIND_LOG_TITLE}’에서 ‘🔄 새로 고침’을 누른 뒤 남아 있으면 지워 주세요.`
      );
    if (busyOld.length)
      warn.push(`이전 예약(${allNames(busyOld, '건', NAME_MAX)})은 다른 화면이 바꾸는 중이라 지우지 않았습니다. 그 화면이 끝난 뒤 아래 ‘${REMIND_LOG_TITLE}’을 확인해 주세요.`);
  }
  if (keptOld) warn.push(`새로 걸지 못한 ${keptOld}건은 이전 예약을 그대로 두었습니다.`);
  // 지금 바로 보낸 분·채널의, 흐름이 3번 실패해 멈춘 옛 예약은 '보냄'으로 바꾼다: 그대로 두면 아래 기록의 '다시 보내기'로 한 번 더 간다(R11C-6).
  // 읽은 판(If-Match)을 건다(R12C-10). 메시지 칸은 이번에 간 새 안내로(R17U-5)
  let marked = 0;
  let unmarked = 0;
  const stuckList = stuckSentNow(dayItems, Object.keys(sentNow), channelNow !== undefined);
  // R18C-2: 잡으려던 옛 예약이 다시 읽은 뒤 멈춘 줄이면 위 목록(다시 읽은 때 모습)에 없다. 지금 보낸 곳의 그런 줄은 한 번 더 읽어 넣는다
  const lateStuck = stuckSeen.filter(
    (x, i) =>
      stuckSeen.findIndex((y) => y.id === x.id) === i &&
      !stuckList.some((y) => y.id === x.id) &&
      (x.channel ? channelNow !== undefined : sentNow[(x.to || '').toLowerCase()] !== undefined)
  );
  if (lateStuck.length) {
    try {
      const fresh = await sender.itemsOn(date);
      for (const x of lateStuck) {
        const cur = fresh.find((y) => y.id === x.id);
        if (cur && stuckItem(cur)) stuckList.push(cur);
      }
    } catch {
      unmarked += lateStuck.length;
    }
  }
  for (const x of stuckList) {
    try {
      const msg = x.channel ? channelNow || undefined : sentNow[(x.to || '').toLowerCase()];
      if (await sender.markSentNow(x.id, d.serverNow(), x.etag, msg)) marked++;
      else unmarked++;
    } catch {
      unmarked++;
    }
  }
  if (unmarked)
    warn.push(`멈춰 있던 옛 예약 ${unmarked}건을 '보냄'으로 바꾸지 못했습니다. 아래 ‘${REMIND_LOG_TITLE}’에서 그 줄은 다시 보내지 마세요(두 번 갑니다).`);
  if (tidy.length) {
    // R18C-3: 보낸 것은 확실하니 '보냈는지 모름'처럼 받는 분께 확인하라고 하지 않는다
    const kinds = tidy.map((x) => x.how);
    const verb = kinds.every((h) => h === 'morning') ? '걸었지만' : kinds.every((h) => h === 'now') ? '보냈지만' : '보내거나 걸었지만';
    warn.push(
      `새 안내는 ${verb} 옛 예약 정리만 못 한 곳(${allNames(
        tidy.map((x) => x.name),
        '곳',
        NAME_MAX
      )}): 옛 예약 ${tidy.reduce((a, x) => a + x.n, 0)}건을 지우거나 '보냄'으로 적지 못해 아래 ‘${REMIND_LOG_TITLE}’에 '확인 필요'로 남았습니다. 그 옛 예약은 자동으로 가지 않으니 다시 보내지 말고, 기록에서 확인한 뒤 지워 주세요.` +
        (kinds.some((h) => h === 'now')
          ? ` 이미 보낸 곳(${allNames(
              tidy.filter((x) => x.how === 'now').map((x) => x.name),
              '곳',
              NAME_MAX
            )})은 두 번 가지 않게 이 화면에서는 그날 다시 지금 바로 보내기(올리기)로 눌러도 보내지 않습니다(‘시험 날 예약’은 걸 수 있음).`
          : '')
    );
  }
  if (stuckOld)
    warn.push(
      `옛 예약 ${stuckOld}건은 바꾸다 멈춰 아래 ‘${REMIND_LOG_TITLE}’에 '확인 필요'로 남았습니다. 갔는지 알 수 없어 다시 보내기에서 빠지니 받는 분께 확인해 주세요.`
    );
  // R19U-1: 아침 예약으로 바꾸려다 되돌리지 못한 줄은 잡힌 채라 자동으로 가지 않고, 시험 날 아침 전이라 받는 분께 물을 것도 없다(새로 걸지 못한 곳은 '실패'에 나옴)
  if (stuckMorning)
    warn.push(
      `시험 날 예약으로 바꾸려던 옛 예약 ${stuckMorning}건은 되돌리지 못해 아래 ‘${REMIND_LOG_TITLE}’에 '확인 필요'로 남았습니다. 그 줄은 자동으로 가지 않으니 그분·채널께 다시 걸고, 그 ‘확인 필요’ 줄은 지워 주세요.`
    );
  if (stuckCh)
    warn.push(
      `채널 옛 예약 ${stuckCh}건은 바꾸다 멈춰 아래 ‘${REMIND_LOG_TITLE}’에 '확인 필요'로 남았습니다. 그 줄은 자동으로 올라가지 않으니 채널에 이번 게시가 없으면 다시 올리고, 그 ‘확인 필요’ 줄은 지워 주세요.`
    );
  const nowMs = d.serverNow().getTime();
  if (busyNames.length) {
    // R16U-3: 건너뛰기는 잡힌 때부터 15분 동안이라 언제 다시 하면 되는지 시각으로 알린다(그 전에 다시 보내면 또 건너뜀)
    const late = nowMs + CLAIM_FRESH_MIN * 60000;
    const others = busy.rows.filter((x) => selfRows.indexOf(x) < 0);
    const base = others.length ? freeAtOf(others, nowMs) : late;
    const freeAt = busyLate ? Math.max(late, others.length ? base : 0) : base;
    // R17F-2: 그 시각 뒤 그분 줄이 '확인 필요'로 남아 있으면 다른 화면의 안내가 갔을 수 있다(그 화면의 지금 보내기는 새 줄을 만들지 않음)
    warn.push(
      `다른 화면이 같은 옛 예약을 바꾸는 중이라 이번에 보내거나 걸지 않은 곳(${allNames(busyNames, '곳', NAME_MAX)}): 두 번 가지 않게 그대로 두었습니다. 다른 화면이 끝나면 아래 ‘${REMIND_LOG_TITLE}’에 그분·채널의 새 안내(예약 중·보냄)가 보입니다. ${busyUntilLabel(freeAt, d.skew())}이 지나도 새 안내가 없으면 다시 보내 주세요(그때부터는 건너뛰지 않습니다). 다만 그분·채널의 옛 예약이 '확인 필요'로 남아 있으면 다른 화면의 안내가 갔을 수 있으니 받는 분께 먼저 확인해 주세요.`
    );
  }
  if (selfSkips.length) {
    // R17C-1·R18C-1: 앞서 이 화면이 보냈는지(걸었는지) 모르는 곳. 다시 누르면 두 번 갈 수 있어 15분 동안 건너뛴다. 할 일은 한 일마다 다르게(R18U-3)
    const freeAt = Math.max(freeAtOf(selfRows, nowMs), ...unsureNow.map((u) => u.at + CLAIM_FRESH_MIN * 60000));
    warn.push(...selfSkipText(selfSkips, busyUntilLabel(freeAt, d.skew()), true));
  }
  // 앞서 이 화면에서 이미 보냈는데 옛 예약 정리만 못 한 곳(보낸 것은 확실: '보냈는지 모름'이 아님)
  if (sentSkips.length) warn.push(...sentSkipText(sentSkips, true));
  if (otherNames.length)
    warn.push(
      `확인 창을 보는 사이 다른 화면이 새 안내를 건 곳(${allNames(otherNames, '곳', NAME_MAX)}): 두 번 가지 않게 이번에 보내거나 걸지 않았습니다. 아래 ‘${REMIND_LOG_TITLE}’에서 ‘🔄 새로 고침’을 눌러 그 안내를 확인하고, 내용이 다르면 다시 보내 주세요.`
    );
  return {
    n,
    left: !!(failed.length || raced.length || unsure.length || busyNames.length || otherNames.length || selfSkips.length || sentSkips.length) || !channelDone,
    ok: !failed.length && !o.noAccount.length && !o.twins.length && !warn.length && !raced.length && !unsure.length,
    text:
      `${personal === 'morning' ? '예약했습니다' : '보냈습니다'}: 개인 ${n}명${self ? '(본인 제외)' : ''}` +
      (chWhen === 'none' ? '' : channelDone ? `, 채널 ${chWhen === 'morning' ? '게시 예약' : '게시'}(파일은 채널 파일 › 감독배정표 폴더에 올림)` : '') +
      '.' +
      (o.noAccount.length ? ` 계정을 못 찾은 분: ${o.noAccount.join(', ')}.` : '') +
      (o.twins.length ? ` 같은 이름이 여럿이라 못 보낸 분: ${o.twins.join(', ')}.` : '') +
      (failed.length ? ` 실패: ${failed.join(', ')}.` : '') +
      (unsure.length
        ? personal === 'morning'
          ? // R19U-1·R19U-2: 할 일은 하나(기록에서 이번 내용인 '예약 중' 줄 확인). 받는 분께 묻지 않음. 다시 거는 방법은 고른 방법 그대로
            ` 연결이 끊기거나 시간이 넘어 예약됐는지 알 수 없는 분(${unsure.join(', ')}): 두 번 걸리지 않게 다시 하지 않았습니다. ${morningLook('그분')}이 있는지 확인해 주세요${
              replaceOld ? '' : KEEP_LOOK
            }. 같은 화면에서 다시 눌러도 ${busyUntilLabel(unsureAt + CLAIM_FRESH_MIN * 60000, d.skew())}까지는 이분께 걸지 않으니, 없으면 그 뒤 ${morningAgain(!replaceOld)}.` +
            (unsureHeld ? ` 이전 예약 ${unsureHeld}건은 '확인 필요'로 남아 자동으로 가지 않으니 확인한 뒤 지워 주세요.` : '')
          : ` 연결이 끊기거나 시간이 넘어 보냈는지 알 수 없는 분(${unsure.join(', ')}): 두 번 가지 않게 다시 하지 않았습니다${
              unsureHeld ? `(이전 예약 ${unsureHeld}건은 '확인 필요'로 남김)` : ''
            }. 받는 분께 받았는지 확인해 주세요. 같은 화면에서 다시 눌러도 ${busyUntilLabel(unsureAt + CLAIM_FRESH_MIN * 60000, d.skew())}까지는 이분께 보내지 않습니다.`
        : '') +
      (raced.length
        ? ` 그사이 자동 보내기나 다른 화면이 옛 예약을 먼저 보낸 분(${raced.join(', ')})께는 두 번 가지 않게 이번에 ${personal === 'morning' ? '새로 걸지' : '보내지'} 않았습니다(내용이 바뀌었으면 다시 해 주세요).`
        : '') +
      (marked ? ` 자동 보내기가 못 보내고 멈춰 있던 같은 분·채널의 옛 예약 ${marked}건은 '보냄'으로 바꿨습니다(두 번 가지 않게).` : '') +
      (warn.length ? ` ${warn.join(' ')}` : '')
  };
}
