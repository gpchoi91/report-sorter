import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, isAdmin, saveSettingsAs } from '../services/config';
import { Graph, clockSkewOf, friendlyError, serverNowOf } from '../services/graph';
import { offDayNote } from '../services/classChange';
import { allNames, shortName } from '../services/classify';
import { ITeacher, loadTeacherList, teacherSource } from '../services/teachers';
import { HOMONYM_CELL_MSG, ambiguousName, appHomonyms, homonymEmail, homonymKnown, homonymLinks, homonymMissingMsg, homonymSentNote, sameName, sharedEmails } from '../services/names';
import { isoDate } from '../services/dates';
import { audit } from '../services/audit';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import { IChannelRef } from '../services/enrollment';
import {
  IExamPerson,
  IExamPlan,
  channelTarget,
  examChannelHtml,
  examChannelTitle,
  examDayLabel,
  examMessageHtml,
  partnerText,
  examTitle,
  parseExamSheets
} from '../services/examProctor';
import {
  ExamSender,
  stuckSentNow,
  IExamItem,
  IExamRecheck,
  busyUntilLabel,
  dueSoon,
  examBusy,
  examChannelStopText,
  examRowWho,
  examTargets,
  madeNewRow,
  recheckDay,
  replaceOldRows
} from '../services/examSend';
import { dataImageTag, fitDataUrl } from '../services/chatImage';
import { IBannerImage, announcementBody, askChannelConsent, prepareBannerImage } from '../services/enrollment';
import { attachmentId } from '../services/teachers';
import { ChannelPicker } from './EnrollmentView';
import { Guide } from './Guide';
import { useConfirm } from './Confirm';
import { TimePick } from './TimePick';
import { canReserve, earliestReserve, noTimeLeftText, reserveBlockedText } from '../services/timePick';
import { safeChatHtml } from './safeHtml';
import { REMIND_LOG_TITLE, RemindLog } from './RemindLog';
import { isExamRow } from '../services/remindLog';
import { CLAIM_FRESH_MIN } from '../services/dutyRemind';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  onSettings: (s: IAppSettings) => void;
}

type When = 'morning' | 'now' | 'none';
/** 목록 메시지 칸에 담을 수 있는 글자 수(여러 줄 텍스트 칸 한도 안쪽) */
const MESSAGE_MAX = 60000;
const DEFAULT_TIME = '07:30';
/** 경고 한 줄에 적는 이름 수(넘으면 ' 외 n건', 좁은 팀즈 탭에서 결과 막대가 너무 길지 않게, R15U-11) */
const NAME_MAX = 10;
/** 이 컴퓨터 시계가 서버 시각과 이만큼 넘게 다르면 확인 창에 알린다(R16F-2) */
const CLOCK_WARN_MS = 5 * 60000;

/** 시각은 24시간으로('07:30', '13:10') — 브라우저·언어에 따라 오전/오후가 섞이지 않게(2회차 D 낮음) */
const timeLabel = (t: string): string => {
  const [h, m] = t.split(':').map(Number);
  return `${h < 10 ? '0' : ''}${h}:${m < 10 ? '0' : ''}${m}`;
};


export function ExamView(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const admin = isAdmin(config, data);
  const myName = shortName(data.me.displayName);
  const sender = React.useMemo(() => new ExamSender(graph, config), [graph, config]);
  const [ask, askEl] = useConfirm();
  const channel = data.settings.exam && data.settings.exam.channel;
  const [chEdit, setChEdit] = React.useState(false);
  const [note, setNote] = React.useState<string | undefined>();
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [file, setFile] = React.useState<{ name: string; data: ArrayBuffer } | undefined>();
  const [plan, setPlan] = React.useState<IExamPlan | undefined>();
  const [parseErr, setParseErr] = React.useState<string | undefined>();
  const [date, setDate] = React.useState('');
  const [examName, setExamName] = React.useState('');
  const [personal, setPersonal] = React.useState<When>('morning');
  const [chWhen, setChWhen] = React.useState<When>('morning');
  const [personalTime, setPersonalTime] = React.useState(DEFAULT_TIME);
  const [extra, setExtra] = React.useState('');
  const [chExtra, setChExtra] = React.useState('');
  const [chTime, setChTime] = React.useState(DEFAULT_TIME);
  const [attachPersonal, setAttachPersonal] = React.useState(true);
  const [readOnly, setReadOnly] = React.useState(true);
  // 같은 날 이미 걸어 둔(보내기 전) 예약을 지울지. 기본은 지우고 새로 건다
  const [replaceOld, setReplaceOld] = React.useState(true);
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const [subject, setSubject] = React.useState('');
  const [image, setImage] = React.useState<(IBannerImage & { dataUrl: string; name: string }) | undefined>();
  const [imgErr, setImgErr] = React.useState<string | undefined>();
  const [imgOver, setImgOver] = React.useState(false);
  const [preview, setPreview] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [result, setResult] = React.useState<{ ok: boolean; text: string } | undefined>();
  const today = isoDate();
  // 화면을 오래 열어 두어도 고를 수 있는 시각이 지금에 맞게(1분마다 다시 그림, R11F-9). 시험 날이 오늘일 때만
  const [, setTick] = React.useState(0);
  React.useEffect(() => {
    if (date !== today) return undefined;
    const id = window.setInterval(() => setTick((t) => t + 1), 60 * 1000);
    return () => window.clearInterval(id);
  }, [date === today]);
  // 시험 날이 오늘이면 지금 + 10분 뒤 시각부터 고를 수 있다(지난 시각은 고르지 못하게, 10회차)
  const reserveMin = date === today ? earliestReserve() : undefined;
  /** 오늘 더 예약할 시각이 없음(23:40 뒤 오늘 시험, R10X-9): 시각 칸을 막고 '지금 보내기'나 다른 날을 안내 */
  const noTimeLeft = date === today && !reserveMin;
  /** 예약을 고른 칸이 있는데 오늘 더 예약할 시각이 없음: '예약하기'를 끈다(R11U-4) */
  const reserveBlocked = noTimeLeft && (personal === 'morning' || chWhen === 'morning');
  const [listDate, setListDate] = React.useState(today);
  const [listVer, setListVer] = React.useState(0);

  /** 선생님 명단을 읽지 못함(D-11: 빈 명단으로 넘기면 모든 분이 '계정 못 찾음'으로 빠진 채 보내게 된다) */
  const [teacherErr, setTeacherErr] = React.useState<string | undefined>();
  const [teacherVer, setTeacherVer] = React.useState(0);
  React.useEffect(() => {
    setTeacherErr(undefined);
    loadTeacherList(graph, teacherSource(config, data.settings, DEFAULT_CONFIG.teacherGroupMail), data.me.userPrincipalName)
      .then(setTeachers)
      .catch((e) => {
        setTeachers([]);
        setTeacherErr(friendlyError(e));
      });
  }, [graph, config, data.settings.teacherSource, teacherVer]);

  // 같은 이름 선생님(괄호만 다름): 괄호 이름은 담임 명단 이메일·연결표로, 기본 이름만이면 누구인지 모름
  const hom = appHomonyms(data, plan ? plan.people.map((p) => p.name) : []);
  /** 학교 계정 목록(읽었을 때만): 기본 이름만 적힌 같은 이름 칸을 함께 받을 분 찾기 */
  const accounts = teachers && teachers.length ? teachers : undefined;
  const homonymOf = (name: string): ReturnType<typeof homonymEmail> => homonymEmail(name, hom, data.homerooms, homonymLinks(data.settings));
  const teacherOf = (name: string): ITeacher | undefined => {
    const h = homonymOf(name);
    if (h.kind === 'unknown') return undefined;
    if (h.kind === 'email') return (teachers || []).find((t) => t.email.toLowerCase() === h.email);
    const same = (teachers || []).filter((t) => sameName(name, t.name, hom));
    return same.length === 1 ? same[0] : undefined;
  };
  /** 명단에 같은 이름이 둘 이상이라 누구에게 보낼지 모름(같은 이름 선생님인데 누구인지 모르면 2로 센다) */
  const sameNameCount = (name: string): number =>
    homonymOf(name).kind === 'unknown' ? 2 : (teachers || []).filter((t) => sameName(name, t.name, hom)).length;
  const bareNames = plan ? plan.people.map((p) => p.name).filter((n) => ambiguousName(n, hom)) : [];
  /** 기본 이름만 적힌 감독 칸을 실제로 받을 분 수(계정 목록·연결표 등으로 찾은 분 중 선생님 명단에 있는 분) */
  const sharedCount = (name: string): number => {
    const known = homonymKnown(data);
    const sh = sharedEmails(name, hom, known.names.concat(plan ? plan.people.map((x) => x.name) : []), known.homerooms, known.links, [], accounts);
    return sh.emails.filter((m) => (teachers || []).some((x) => x.email.toLowerCase() === m)).length;
  };

  const pick = async (f: File): Promise<void> => {
    setParseErr(undefined);
    setPlan(undefined);
    setResult(undefined);
    try {
      const buf = await f.arrayBuffer();
      const wb = await loadWorkbook(f.name, buf);
      const sheets = wb.worksheets;
      const num = sheets.find((s) => s.name.replace(/\s/g, '') === '넘버');
      const main = sheets.find((s) => s.name.replace(/\s/g, '') === '배정') || sheets.find((s) => s !== num);
      if (!main) throw new Error("'배정' 시트를 찾지 못했습니다.");
      if (!num) throw new Error("감독 번호를 이름으로 바꿀 '넘버' 시트가 없습니다.");
      const p = parseExamSheets(sheetToRows(main), sheetToRows(num), {
        fallbackYear: Number(today.slice(0, 4)),
        todayMonth: Number(today.slice(5, 7)),
        knownNames: (teachers || []).map((t) => t.name)
      });
      if (!p.people.length) throw new Error('감독 배정을 하나도 찾지 못했습니다. 양식이 맞는지 확인해 주세요.');
      setFile({ name: f.name, data: buf });
      setPlan(p);
      setDate(p.date);
      setExamName(p.examName);
      setSubject(`${p.date ? `${examDayLabel(p.date)} ` : ''}${p.examName} 감독배정표 (${myName} 선생님)`);
      setPreview(p.people[0].name);
    } catch (e) {
      setParseErr(friendlyError(e));
    }
  };

  const clearFile = (): void => {
    setFile(undefined);
    setPlan(undefined);
    setParseErr(undefined);
    setResult(undefined);
    setPreview(undefined);
    setDate('');
    setExamName('');
    setSubject('');
  };

  const channelPreview = file
    ? examChannelHtml({
        appName: props.appName,
        date,
        examName,
        fileName: file.name,
        fileUrl: '#',
        count: personal === 'none' || !plan ? 0 : plan.people.filter((p) => !!teacherOf(p.name)).length,
        extra: chExtra,
        by: myName
      })
    : '';

  const htmlFor = (p: IExamPerson, when: When, fileUrl?: string): string =>
    examMessageHtml({
      appName: props.appName,
      name: p.name,
      date,
      examName,
      duties: p.duties,
      channelName: channel && channel.channelName,
      today: when === 'morning' || date === today,
      file: attachPersonal && file ? { name: file.name, url: fileUrl || '#' } : undefined,
      extra
    });

  const loadImage = async (f: File | undefined): Promise<void> => {
    setImgErr(undefined);
    if (!f) return;
    if (f.type && f.type.indexOf('image/') !== 0) return setImgErr('그림 파일(jpg, png 등)만 배경 이미지로 쓸 수 있습니다.');
    try {
      const im = await prepareBannerImage(f);
      setImage({ ...im, name: f.name });
    } catch (e) {
      setImgErr(friendlyError(e));
    }
  };
  const dropProps = {
    onDragOver: (ev: React.DragEvent) => {
      ev.preventDefault();
      setImgOver(true);
    },
    onDragLeave: () => setImgOver(false),
    onDrop: (ev: React.DragEvent) => {
      ev.preventDefault();
      setImgOver(false);
      loadImage(ev.dataTransfer.files && ev.dataTransfer.files[0]).catch(() => undefined);
    }
  };

  const run = async (): Promise<void> => {
    if (!plan || !file) return;
    if (teacherErr) return setResult({ ok: false, text: `선생님 명단을 읽지 못해 보낼 수 없습니다(${teacherErr}). 위 '다시 시도'를 눌러 주세요.` });
    if (!date) return setResult({ ok: false, text: '시험 날을 찾지 못했습니다. 위 \'시험 날\'에서 날짜를 골라 주세요.' });
    const pBad = personal === 'morning' && !canReserve(date, personalTime, today);
    const cBad = chWhen === 'morning' && !canReserve(date, chTime, today);
    // 막힌 칸의 선택지 이름만(R12U-17)
    if (pBad || cBad) return setResult({ ok: false, text: reserveBlockedText(examDayLabel(date), pBad, cBad) });
    const needFile = chWhen !== 'none' || (personal !== 'none' && attachPersonal);
    if (needFile && !channel) return setResult({ ok: false, text: '감독배정표를 올릴 채널을 먼저 정해 주세요(개인 채팅에 붙이는 파일도 채널 파일에 올립니다).' });
    // 기본 이름만 적힌 같은 이름 감독: 놓치지 않게 같은 이름 선생님 모두(학교 계정 목록의 같은 기본 이름 계정 + 아는 계정)에게 보낸다
    // (끝에 사람 수에 맞춘 한 줄, 과도기 안전). 같은 계정이 여러 이름으로 잡히면 이메일로 하나로(I3)
    const known = homonymKnown(data);
    const { targets, lost, nShared } = examTargets<ITeacher>(
      plan.people,
      teacherOf,
      (name) => (ambiguousName(name, hom) ? sharedEmails(name, hom, known.names.concat(plan.people.map((x) => x.name)), known.homerooms, known.links, [], accounts) : undefined),
      (m) => (teachers || []).find((x) => x.email.toLowerCase() === m)
    );
    const missing = targets.filter((x) => !x.t).map((x) => x.p.name);
    const twins = missing.filter((n) => sameNameCount(n) > 1);
    const noAccount = missing.filter((n) => twins.indexOf(n) < 0);
    const off = offDayNote(date, data.settings.duty && data.settings.duty.offDays);
    // 이 날 걸어 둔 예약을 읽지 못하면 멈춘다(D-23: 빈 목록으로 보면 옛 예약을 못 지워 같은 알림이 두 번 간다)
    let old: IExamItem[];
    /** 이 날 감독 줄 모두(보낸 것 포함). 지금 보내기 뒤 멈춘 옛 예약을 '보냄'으로 바꿀 때 씀(R11C-6) */
    let dayItems: IExamItem[];
    try {
      dayItems = await sender.itemsOn(date);
      old = dayItems.filter((x) => !x.sent);
    } catch (e) {
      return setResult({ ok: false, text: `이 날 걸어 둔 감독 예약을 읽지 못해 멈췄습니다(${friendlyError(e)}). 같은 알림이 두 번 가지 않게, 잠시 뒤 다시 해 주세요.` });
    }
    const what = [
      personal !== 'none' ? `개인 채팅 ${targets.length - missing.length}명(${personal === 'morning' ? `시험 날 ${timeLabel(personalTime)} 예약` : '지금 보내기'})` : '',
      chWhen !== 'none' ? `채널 게시(${chWhen === 'morning' ? `시험 날 ${timeLabel(chTime)} 예약` : '지금 올리기'})` : ''
    ]
      .filter(Boolean)
      .join(', ');
    if (!what) return;
    // R15F-1: 다른 화면이 방금 잡은 옛 예약(CLAIM_MARK, 15분 안). 잡힌 줄은 보냄 = 예라 위 old에서 빠지므로, 그대로 두면 이 화면은 잡을 줄도
    // 'busy'도 없이 새 예약을 걸거나 지금 보내 같은 분께 두 번 간다. 그 분·채널은 이번에 보내거나 걸지 않고 이름을 알린다(오래된 잡힘은 '확인 필요').
    // 15분은 서버 시각으로 잰다(R16F-2). 이 화면이 잡았다 마무리를 확인하지 못한 줄은 빼고 센다(R16C-2). 여기서 센 것은 확인 창 글에만 쓰고,
    // '보내기'를 누른 뒤 목록을 다시 읽어 다시 센다(R16C-1)
    const targetMails = targets.filter((x) => !!x.t).map((x) => x.t!.email.toLowerCase());
    const busyHere = examBusy(dayItems, serverNowOf(graph), sender.ownClaims()).rows.filter((x) =>
      x.channel ? chWhen !== 'none' : personal !== 'none' && targetMails.indexOf(x.to.toLowerCase()) >= 0
    );
    const skew = clockSkewOf(graph);
    // 옛 예약 가운데 이번에 잡아 바꿀 줄(R12C-5): 바꿔 걸기면 받는 분·채널의 보내기 전 줄 모두, 아니면 지금 보내기가 대신할 곧 갈 줄만
    const nowMails = targets.filter((x) => !!x.t).map((x) => x.t!.email.toLowerCase());
    const oldOf = (mail?: string): IExamItem[] => old.filter((x) => (mail ? !x.channel && x.to.toLowerCase() === mail : x.channel));
    const claimOf = (rows: IExamItem[], when: When): IExamItem[] => (replaceOld ? rows : when === 'now' ? rows.filter((x) => dueSoon(x)) : []);
    const dueN = replaceOld
      ? 0
      : (personal === 'now' ? old.filter((x) => !x.channel && nowMails.indexOf(x.to.toLowerCase()) >= 0 && dueSoon(x)).length : 0) +
        (chWhen === 'now' ? oldOf().filter((x) => dueSoon(x)).length : 0);
    /** 바꿔 잡을 이전 예약 가운데 예약 시각이 다 된 줄(자동 보내기가 막 보내는 중일 수 있음, R13F-10) */
    const nearN = replaceOld ? old.filter((x) => dueSoon(x)).length : dueN;
    const meT = targets.find((x) => !!x.t && x.t.id === data.me.id);
    const myMail = meT && meT.t ? meT.t.email.toLowerCase() : '';
    /** 지금 보내는 분·채널의 바꿔 잡을 옛 예약: 지우지 않고 '보냄'으로 바꾼다(R16F-1: 다른 화면이 같은 옛 예약으로 또 보내지 않게) */
    const nowOldN = replaceOld
      ? (personal === 'now' ? old.filter((x) => !x.channel && nowMails.indexOf(x.to.toLowerCase()) >= 0 && x.to.toLowerCase() !== myMail).length : 0) +
        (chWhen === 'now' ? oldOf().length : 0)
      : 0;
    const ok = await ask(
      `${examDayLabel(date)} ${examName} 감독 안내를 보냅니다: ${what}.` +
        // 10회차: 예약 알림 흐름이 매일(토·일 포함) 돌아서 주말·쉬는 날 예약도 그대로 간다(막지 않고 날짜만 확인)
        (off ? `\n• ${examDayLabel(date)}은 ${off}입니다. 예약 알림은 이 날에도 그대로 가니, 시험 날이 맞는지 확인해 주세요.` : '') +
        (noAccount.length ? `\n• 계정을 찾지 못해 못 보내는 분: ${noAccount.join(', ')}` : '') +
        (twins.length ? `\n• 같은 이름이 여럿이라 못 보내는 분(직접 알려 주세요): ${twins.join(', ')}` : '') +
        (nShared ? `\n• 같은 이름 선생님 칸 ${nShared}곳은 기본 이름만 적혀 같은 이름 선생님께 함께 보냅니다(메시지 끝에 안내 한 줄).` : '') +
        (lost ? `\n• ${homonymMissingMsg(lost)}.` : '') +
        (busyHere.length
          ? `\n• 다른 화면이 바꾸는 중인 예약 ${busyHere.length}건(${allNames(busyHere.map((x) => examRowWho(x, teachers)), '건', NAME_MAX)})은 두 번 가지 않게 이번에 보내거나 걸지 않습니다.`
          : '') +
        (old.length
          ? replaceOld
            ? `\n• 이 날 이미 걸어 둔 감독 예약 ${old.length}건(보내기 전)은 새로 건 뒤에 지웁니다.` +
              (nowOldN ? ` 그 가운데 지금 보내는 분·채널의 ${nowOldN}건은 지우지 않고 '보냄'으로 바꿉니다(두 번 가지 않게).` : '')
            : `\n• 이 날 이미 걸어 둔 감독 예약 ${old.length}건(보내기 전)은 그대로 두고 새로 더 겁니다.`
          : '') +
        (dueN ? `\n• 그 가운데 지금 보내는 분·채널의, 예약 시각이 다 된 ${dueN}건은 두 번 가지 않게 '보냄'으로 바꿉니다.` : '') +
        // R13F-10: 자동 보내기가 목록을 읽고 보내는 사이(10분마다 도는 때 바로 뒤 몇 분)는 앱이 막지 못한다
        (nearN
          ? `\n• 다만 예약 시각이 다 된 이전 예약 ${nearN}건은 자동 보내기가 막 보내는 중(10분마다 도는 때 바로 뒤 몇 분)이면 막지 못해 두 번 갈 수 있습니다. 예약 시각 10분 전부터 10분 뒤까지는 기다렸다가 하면 안전합니다.`
          : '') +
        // R16F-2: 시계 차이가 크면 알린다(다른 화면이 바꾸는 중인지는 서버 시각으로 보니 판정은 그대로)
        (skew !== undefined && Math.abs(skew) > CLOCK_WARN_MS
          ? `\n• 이 컴퓨터 시계가 Microsoft 서버 시각과 약 ${Math.round(Math.abs(skew) / 60000)}분 ${skew > 0 ? '늦습니다' : '빠릅니다'}. 예약 시각 안내가 어긋날 수 있으니 시계를 맞춰 주세요.`
          : ''),
      off || noAccount.length || twins.length ? '그래도 보내기' : '보내기'
    );
    if (!ok) return;
    setBusy(true);
    setResult(undefined);
    try {
      // 지금 채널에 올릴 때는 확인 창의 '보내기'를 누른 바로 그때(시간 열 확인·파일 올리기 같은 다른 일 전에) 채널 권한부터 받는다.
      // 늦게 받으면 웹 버전에서 브라우저가 동의 창을 팝업 차단으로 막는다(주간 계획과 같게, R4C-8·R5C-4).
      // 권한 창에서 멈추면 아무것도 보내지 않고 로그인 쪽이 만든 쉬운 글만 보인다
      if (chWhen === 'now' && channel) {
        try {
          await askChannelConsent(graph);
        } catch (e) {
          setResult({ ok: false, text: examChannelStopText(friendlyError(e), personal !== 'none') });
          return;
        }
      }
      if (personal === 'morning' || chWhen === 'morning') await sender.ensureTimeColumn();
      let uploaded: Awaited<ReturnType<ExamSender['uploadToChannel']>> | undefined;
      const warn: string[] = [];
      if (needFile && channel) uploaded = await sender.uploadToChannel(channel, file.name, file.data);
      // 학교 구성원이 여는 링크(채널 구성원이 아닌 선생님도 개인 채팅에서 열 수 있게)
      let fileUrl = uploaded ? uploaded.webUrl : undefined;
      if (uploaded) {
        try {
          fileUrl = await sender.orgLink(uploaded);
        } catch (e) {
          warn.push(`학교 구성원 보기 링크를 만들지 못해 채널 구성원만 열 수 있습니다(${friendlyError(e)}).`);
        }
        if (readOnly)
          try {
            await sender.membersReadOnly(uploaded);
          } catch (e) {
            warn.push(
              `채널 구성원 권한을 '보기 가능'으로 바꾸지 못했습니다(${friendlyError(e)}). 관리자가 Entra 앱에 SharePoint 위임 권한 AllSites.FullControl을 더하고 동의해야 합니다. 그 전에는 채널 파일 › 감독배정표 › 파일의 '액세스 관리'에서 구성원을 보기 가능으로 바꿔 주세요.`
            );
          }
      }
      // R16C-1·R16F-1: 확인 창을 보는 사이 다른 화면이 같은 옛 예약을 바꿔 끝냈을 수 있다. '보내기'를 누른 뒤 이 날 줄을 다시 읽어
      // 옛 예약·바꾸는 중을 다시 센다(recheckDay). 다시 읽지 못하면 아무것도 보내거나 걸지 않는다
      let re: IExamRecheck;
      try {
        re = await recheckDay(sender, date, dayItems, old, serverNowOf(graph));
      } catch (e) {
        setResult({
          ok: false,
          text: `이 날 걸어 둔 감독 예약을 다시 읽지 못해 멈췄습니다(${friendlyError(e)}). 같은 알림이 두 번 가지 않게 아무것도 보내거나 걸지 않았습니다${
            uploaded ? '(감독배정표 파일은 채널에 올렸습니다)' : ''
          }. 잠시 뒤 다시 해 주세요.`
        });
        return;
      }
      // 다시 센 옛 예약으로 바꾼다(앞서 만든 oldOf 등이 같은 배열을 보므로 내용만 갈아 끼움)
      old.splice(0, old.length, ...re.old);
      dayItems = re.day;
      /** 처음 읽은 줄과 다시 읽은 줄 모두(이 밖의 같은 제목·받는 곳 줄이 새로 걸린 줄) */
      const knownIds = re.knownIds;
      const busy = re.busy;
      const busyMail = busy.mail;
      const busyChannel = busy.channel;
      let n = 0;
      let self = false;
      /** 지금 바로 보내기로 방금 받은 분(이메일) */
      const sentNow: string[] = [];
      let channelNow = false;
      const failed: string[] = [];
      /** 그사이 흐름이 옛 예약을 먼저 보내 이번에 보내지 않은 분(두 번 가지 않게, R12C-5) */
      const raced: string[] = [];
      /** 바꾸다 멈춰 '확인 필요'로 남은 옛 예약 수 */
      let stuckOld = 0;
      /** 새로 못 건(보내지 못한) 분의, 되돌려 그대로 둔 옛 예약 수 */
      let keptOld = 0;
      /** 이번에 잡아 바꾼(또는 되돌린) 옛 예약. 나머지만 아래에서 지운다 */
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
      /** 잡기가 '바꾸는 중'(412)으로 끝난 곳이 있음: 끝날 때를 몰라 지금부터 15분으로 알린다(R16U-3) */
      let busyLate = false;
      /** 확인 창을 보는 사이 다른 화면이 새 안내를 걸어 이번에 하지 않은 곳(R16C-1·R16F-1) */
      const otherNames: string[] = [];
      /** 받는 분 이메일 → 이름(모르면 이메일). 채널 줄은 '채널 게시'(R14U-7) */
      const whoOf = (x: IExamItem): string => examRowWho(x, teachers);
      let channelDone = chWhen === 'none';
      if (personal !== 'none')
        for (const { p, t, shared } of targets) {
          if (!t) continue;
          const mail = t.email.toLowerCase();
          // 다른 화면이 이 분의 옛 예약을 지금 바꾸는 중(R15F-1): 이번에 보내거나 걸지 않는다(그 화면이 마무리하면 한 번만 감)
          if (busyMail(mail)) {
            busyNames.push(p.name);
            // 이 분의 잡히지 않은 옛 예약도 아래 '나머지 지우기'에서 건드리지 않는다(새로 걸지 않았으니 지우면 알림이 사라짐)
            oldOf(mail).forEach((x) => handled.push(x.id));
            continue;
          }
          // 나 자신에게는 지금 보내지 않는다(보낸 수에 넣지 않고 따로 적음, D-38). 바꿔 걸기면 내 옛 예약은 지운다
          const mine = personal === 'now' && t.id === data.me.id;
          const rows = mine ? (replaceOld ? oldOf(mail) : []) : claimOf(oldOf(mail), personal);
          rows.forEach((x) => handled.push(x.id));
          const note = shared ? homonymSentNote(shared.sent, shared.missing) : '';
          const html = note ? `${htmlFor(p, personal, fileUrl)}<p>${note}</p>` : htmlFor(p, personal, fileUrl);
          const res = await replaceOldRows(
            sender,
            rows,
            async () => {
              if (personal === 'morning')
                await sender.add({ Title: examTitle(date, t.email), NotifyDate: date, ToEmail: t.email, Message: html, Sent: false, Sender: myName }, personalTime);
              else if (!mine) await graph.sendOneOnOne(data.me.id, t.id, html);
            },
            // 바꿔 걸기의 옛 예약은 지운다. 다만 지금 보내기가 대신한 옛 예약은 '보냄'으로 남긴다(R16F-1: 확인 창을 띄워 둔 다른 화면이
            // 그 옛 예약을 잡으려 하면 '보냄'으로 보여 두 번 보내지 않음). 내 옛 예약(나에게는 보내지 않음)은 지운다
            replaceOld && (personal === 'morning' || mine) ? 'delete' : 'sent',
            new Date(),
            personal === 'morning' ? madeNew(examTitle(date, t.email), t.email) : undefined,
            otherMade
          );
          stuckOld += res.unfinished + res.unreleased + res.unknown;
          if (res.unknownAct) {
            unsure.push(p.name);
            continue;
          }
          if (res.busy) {
            busyNames.push(p.name);
            busyLate = true;
            continue;
          }
          if (res.otherNew) {
            otherNames.push(p.name);
            continue;
          }
          if (res.raced) {
            raced.push(p.name);
            continue;
          }
          if (!res.ok) {
            failed.push(p.name);
            keptOld += rows.length - res.unreleased;
            continue;
          }
          if (mine) {
            self = true;
            continue;
          }
          if (personal === 'now') sentNow.push(mail);
          n++;
        }
      if (chWhen !== 'none' && channel && uploaded && busyChannel) {
        // 다른 화면이 채널 옛 예약을 바꾸는 중(R15F-1): 이번 채널 게시는 하지 않는다. 채널 옛 예약은 아래에서도 건드리지 않음
        busyNames.push('채널 게시');
        channelDone = false;
      } else if (chWhen !== 'none' && channel && uploaded) {
        const base = { appName: props.appName, date, examName, fileName: uploaded.name, fileUrl: fileUrl || uploaded.webUrl, count: n, extra: chExtra, by: myName };
        let chAct: () => Promise<void>;
        if (chWhen === 'morning') {
          // 흐름은 알림 배너를 못 올리므로, 배너 제목은 큰 글씨로·배경 이미지는 줄여서 글 안에 넣는다
          const title = subject.trim() || undefined;
          let imagesHtml = '';
          if (image) {
            const room = MESSAGE_MAX - examChannelHtml({ ...base, title }).length - 400;
            const fit = room > 2000 ? await fitDataUrl({ url: image.dataUrl, width: image.width, height: image.height }, room) : undefined;
            if (fit) imagesHtml = dataImageTag(fit);
            else warn.push('배경 이미지가 너무 커서 예약 게시에 넣지 못했습니다.');
          }
          // 흐름의 'Graph HTTP 요청'으로 보낼 알림(배너) 본문. 흐름에 그 단계가 없거나 실패하면 위 글(Message)이 올라간다
          let body: string | undefined;
          if (title) {
            const fid = attachmentId(uploaded.eTag);
            const files = fid ? [{ id: fid, url: uploaded.webUrl, name: uploaded.name }] : [];
            const html0 = examChannelHtml(base);
            let img: IBannerImage | undefined;
            if (image) {
              // 같은 그림이 두 번(원본·잘라낸 것) 들어가므로 칸 크기의 반씩
              const each = Math.floor((MESSAGE_MAX - JSON.stringify(announcementBody(html0, { title, files })).length - 800) / 2);
              const fit = each > 4000 ? await fitDataUrl({ url: image.dataUrl, width: image.width, height: image.height }, each) : undefined;
              if (fit) {
                const head = fit.url.slice(0, fit.url.indexOf(','));
                img = { base64: fit.url.slice(fit.url.indexOf(',') + 1), contentType: head.slice(5, head.indexOf(';')) || 'image/jpeg', width: fit.width, height: fit.height };
              } else warn.push('배경 이미지가 너무 커서 예약 배너에 넣지 못했습니다(색 배너로 갑니다).');
            }
            body = JSON.stringify(announcementBody(html0, { title, image: img, files }));
          }
          const fields = {
            Title: examChannelTitle(date),
            NotifyDate: date,
            ToEmail: channelTarget(channel.teamId, channel.channelId),
            Message: examChannelHtml({ ...base, title, imagesHtml }),
            Sent: false,
            Sender: myName
          };
          chAct = () => sender.add(fields, chTime, body);
        } else {
          chAct = async () => {
            const r = await sender.postNow(channel, examChannelHtml(base), uploaded!, { title: subject.trim() || undefined, image });
            channelNow = true;
            if (image && r !== 'bannerImage') warn.push('Teams가 배경 이미지 배너를 받아 주지 않아 그림을 글 안에 넣었습니다.');
          };
        }
        const rows = claimOf(oldOf(), chWhen);
        rows.forEach((x) => handled.push(x.id));
        const chVerify = chWhen === 'morning' ? madeNew(examChannelTitle(date), channelTarget(channel.teamId, channel.channelId)) : undefined;
        const res = await replaceOldRows(sender, rows, chAct, replaceOld && chWhen === 'morning' ? 'delete' : 'sent', new Date(), chVerify, otherMade);
        stuckOld += res.unfinished + res.unreleased + res.unknown;
        if (res.ok) channelDone = true;
        else if (res.unknownAct)
          warn.push(
            `채널 게시가 연결이 끊기거나 시간이 넘어 ${chWhen === 'morning' ? '예약됐는지' : '올라갔는지'} 알 수 없습니다(${friendlyError(res.error)}). 두 번 가지 않게 다시 하지 않았으니 채널과 아래 ‘${REMIND_LOG_TITLE}’을 확인해 주세요.`
          );
        else if (res.busy) {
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
      // 읽은 판(If-Match)을 걸어, 그사이 흐름이 보낸 줄은 보낸 기록으로 남긴다(R12C-10). 채널을 못 올렸으면 채널 옛 예약은 그대로
      if (replaceOld) {
        const notRemoved: string[] = [];
        /** 지우려 했는데 그사이 자동 보내기가 먼저 보낸 이전 예약(받는 분 이름, R14U-7) */
        const sentOld: string[] = [];
        /** 다른 화면이 바꾸는 중이라 지우지 못한 이전 예약(잡힌 줄: 자동 보내기는 보내지 않음, R14C-10) */
        const busyOld: string[] = [];
        /** 지웠는지 확인하지 못한 이전 예약(결과를 모르는 실패가 이어짐·다시 읽기 실패, R15U-5) */
        const unreadOld: string[] = [];
        for (const x of old) {
          if (handled.indexOf(x.id) >= 0 || (x.channel && !channelDone)) continue;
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
      // 읽은 판(If-Match)을 건다(R12C-10)
      let marked = 0;
      let unmarked = 0;
      for (const x of stuckSentNow(dayItems, sentNow, channelNow)) {
        try {
          if (await sender.markSentNow(x.id, new Date(), x.etag)) marked++;
          else unmarked++;
        } catch {
          unmarked++;
        }
      }
      if (unmarked)
        warn.push(`멈춰 있던 옛 예약 ${unmarked}건을 '보냄'으로 바꾸지 못했습니다. 아래 ‘${REMIND_LOG_TITLE}’에서 그 줄은 다시 보내지 마세요(두 번 갑니다).`);
      if (stuckOld)
        warn.push(
          `옛 예약 ${stuckOld}건은 바꾸다 멈춰 아래 ‘${REMIND_LOG_TITLE}’에 '확인 필요'로 남았습니다. 갔는지 알 수 없어 다시 보내기에서 빠지니 받는 분께 확인해 주세요.`
        );
      if (busyNames.length) {
        // R16U-3: 건너뛰기는 잡힌 때부터 15분 동안이라 언제 다시 하면 되는지 시각으로 알린다(그 전에 다시 보내면 또 건너뜀)
        const late = serverNowOf(graph).getTime() + CLAIM_FRESH_MIN * 60000;
        const freeAt = busyLate ? Math.max(late, busy.freeAt || 0) : busy.freeAt || late;
        warn.push(
          `다른 화면이 같은 옛 예약을 바꾸는 중이라 이번에 보내거나 걸지 않은 곳(${allNames(busyNames, '곳', NAME_MAX)}): 두 번 가지 않게 그대로 두었습니다. 다른 화면이 끝나면 아래 ‘${REMIND_LOG_TITLE}’에 그분·채널의 새 안내(예약 중·보냄)가 보입니다. ${busyUntilLabel(freeAt, clockSkewOf(graph))}이 지나도 없으면 다시 보내 주세요(그때부터는 건너뛰지 않습니다).`
        );
      }
      if (otherNames.length)
        warn.push(
          `확인 창을 보는 사이 다른 화면이 새 안내를 건 곳(${allNames(otherNames, '곳', NAME_MAX)}): 두 번 가지 않게 이번에 보내거나 걸지 않았습니다. 아래 ‘${REMIND_LOG_TITLE}’에서 ‘🔄 새로 고침’을 눌러 그 안내를 확인하고, 내용이 다르면 다시 보내 주세요.`
        );
      audit('exam', personal === 'morning' ? '감독 안내 예약' : '감독 안내 보냄', n, `${date} ${examName}`);
      setResult({
        ok: !failed.length && !missing.length && !warn.length && !raced.length && !unsure.length,
        text:
          `${personal === 'morning' ? '예약했습니다' : '보냈습니다'}: 개인 ${n}명${self ? '(본인 제외)' : ''}` +
          (chWhen === 'none' ? '' : channelDone ? `, 채널 ${chWhen === 'morning' ? '게시 예약' : '게시'}(파일은 채널 파일 › 감독배정표 폴더에 올림)` : '') +
          '.' +
          (noAccount.length ? ` 계정을 못 찾은 분: ${noAccount.join(', ')}.` : '') +
          (twins.length ? ` 같은 이름이 여럿이라 못 보낸 분: ${twins.join(', ')}.` : '') +
          (failed.length ? ` 실패: ${failed.join(', ')}.` : '') +
          (unsure.length
            ? ` 연결이 끊기거나 시간이 넘어 ${personal === 'morning' ? '예약됐는지' : '보냈는지'} 알 수 없는 분(${unsure.join(', ')}): 두 번 가지 않게 다시 하지 않았습니다(이전 예약이 있으면 '확인 필요'로 남김). 받는 분께 확인해 주세요.`
            : '') +
          (raced.length
            ? ` 그사이 자동 보내기나 다른 화면이 옛 예약을 먼저 보낸 분(${raced.join(', ')})께는 두 번 가지 않게 이번에 ${personal === 'morning' ? '새로 걸지' : '보내지'} 않았습니다(내용이 바뀌었으면 다시 해 주세요).`
            : '') +
          (marked ? ` 자동 보내기가 못 보내고 멈춰 있던 같은 분·채널의 옛 예약 ${marked}건은 '보냄'으로 바꿨습니다(두 번 가지 않게).` : '') +
          (warn.length ? ` ${warn.join(' ')}` : '')
      });
      setListDate(date);
      setListVer((v) => v + 1);
    } catch (e) {
      setResult({
        ok: false,
        text: `하지 못했습니다: ${friendlyError(e)}${replaceOld && old.length ? ' 이전 예약은 지우지 않았습니다.' : ''}`
      });
    } finally {
      setBusy(false);
    }
  };


  const cur = plan && plan.people.find((p) => p.name === preview);
  return (
    <div>
      {askEl}
      <div className={styles.ccSummary}>
        <span className={styles.muted}>감독배정표 채널:</span>
        <span className={styles.roleTag}>{channel ? `${channel.teamName} › ${channel.channelName}` : '아직 정하지 않음'}</span>
        {admin && <DefaultButton text="📢 채널 정하기" onClick={() => setChEdit(true)} />}
      </div>
      {note && (
        <MessageBar messageBarType={MessageBarType.info} onDismiss={() => setNote(undefined)}>
          {note}
        </MessageBar>
      )}
      {teacherErr && (
        <MessageBar
          messageBarType={MessageBarType.warning}
          isMultiline
          actions={<DefaultButton text="다시 시도" onClick={() => setTeacherVer((v) => v + 1)} />}
        >
          선생님 명단을 읽지 못했습니다({teacherErr}). 지금은 감독 알림을 보내거나 예약할 수 없습니다.
        </MessageBar>
      )}
      <Guide id="exam" manager />

      <div className={styles.section}>
        <h3 className={styles.h3}>1. 감독배정표 엑셀 올리기</h3>
        <div
          className={`${styles.drop} ${styles.dropSmall} ${dragOver ? styles.active : ''}`}
          role="button"
          tabIndex={0}
          style={file ? { display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', justifyContent: 'flex-start', cursor: 'default' } : undefined}
          onClick={() => !busy && !file && inputRef.current?.click()}
          onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && !busy && !file && inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            const f = e.dataTransfer.files[0];
            if (f && !busy) pick(f).catch(() => undefined);
          }}
        >
          {file ? (
            <React.Fragment>
              <span style={{ fontWeight: 600 }}>📄 {file.name}</span>
              <button
                type="button"
                className={styles.enBtn}
                disabled={busy}
                onClick={(e) => {
                  e.stopPropagation();
                  inputRef.current?.click();
                }}
              >
                다른 파일 고르기
              </button>
              <button
                type="button"
                className={styles.enBtn}
                disabled={busy}
                onClick={(e) => {
                  e.stopPropagation();
                  clearFile();
                }}
              >
                ✕ 빼기
              </button>
              <span className={styles.muted}>다른 파일을 끌어다 놓아도 바뀝니다</span>
            </React.Fragment>
          ) : (
            '📊 감독배정표 엑셀을 끌어다 놓거나 눌러서 고르세요'
          )}
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx"
            hidden
            onChange={(e) => {
              const f = e.target.files && e.target.files[0];
              if (f) pick(f).catch(() => undefined);
              e.target.value = '';
            }}
          />
        </div>
        {!teachers && <Spinner size={SpinnerSize.small} label="선생님 명단을 읽는 중..." />}
        {parseErr && <MessageBar messageBarType={MessageBarType.error}>{parseErr}</MessageBar>}
      </div>

      {plan && file && (
        <div className={styles.section}>
          <h3 className={styles.h3}>
            2. 확인하기 · {file.name}
          </h3>
          <div className={styles.ccSummary} style={{ alignItems: 'flex-end' }}>
            <TextField label="시험 날" type="date" value={date} onChange={(_, v) => setDate(v || '')} styles={{ root: { width: 170 } }} />
            <TextField label="시험 이름" value={examName} onChange={(_, v) => setExamName(v || '')} styles={{ root: { width: 200 } }} />
            <span className={styles.muted} style={{ paddingBottom: 8 }}>
              {plan.kind === 'mock' ? '모의고사 양식' : '중간·기말고사 양식'}으로 읽음 · 감독 {plan.people.length}명
              {(
                [
                  ['시험실', plan.counts.room],
                  ['복도', plan.counts.hall],
                  ['대기', plan.counts.wait],
                  ['본부·운영', plan.counts.day]
                ] as [string, number][]
              )
                .filter((x) => x[1] > 0)
                .map((x) => (
                  <React.Fragment key={x[0]}>
                    {' · '}
                    <span style={{ whiteSpace: 'nowrap' }}>
                      {x[0]} {x[1]}건
                    </span>
                  </React.Fragment>
                ))}
            </span>
          </div>
          {!date && <MessageBar messageBarType={MessageBarType.warning}>제목에서 시험 날을 찾지 못했습니다. 시험 날을 골라 주세요.</MessageBar>}
          {plan.warnings.map((w) => (
            <MessageBar key={w} messageBarType={MessageBarType.warning}>
              {w}
            </MessageBar>
          ))}
          {plan.unknownNumbers.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning}>&lsquo;넘버&rsquo; 시트에 없는 번호: {plan.unknownNumbers.join(', ')} (이 칸은 보내지 않습니다)</MessageBar>
          )}
          {bareNames.length > 0 && (
            <MessageBar messageBarType={MessageBarType.warning} isMultiline>
              기본 이름만 적힌 감독: {bareNames.join(', ')}. 같은 이름 선생님이 있어 계정을 찾은 같은 이름 선생님 모두에게 함께 보냅니다(메시지 끝에 안내 한 줄). {HOMONYM_CELL_MSG}
            </MessageBar>
          )}
          <div className={styles.chatSplit}>
            <div className={styles.tableWrap} style={{ maxHeight: 460, overflowY: 'auto' }}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>선생님</th>
                    <th>감독</th>
                  </tr>
                </thead>
                <tbody>
                  {plan.people.map((p) => {
                    const t = teachers ? teacherOf(p.name) : undefined;
                    return (
                      <tr key={p.name} onClick={() => setPreview(p.name)} style={{ cursor: 'pointer', background: p.name === preview ? 'var(--rs-sub)' : undefined }}>
                        <td style={{ whiteSpace: 'nowrap' }}>
                          {/* 줄을 눌러도 되지만, 키보드로도 고를 수 있게 이름을 단추로(R4U-21). 고른 줄은 aria-pressed로도 알린다 */}
                          <button
                            type="button"
                            className={styles.linkBtn}
                            aria-pressed={p.name === preview}
                            title={`${p.name} 선생님께 갈 글 미리 보기`}
                            onClick={(e) => {
                              e.stopPropagation();
                              setPreview(p.name);
                            }}
                          >
                            <b>{p.name}</b>
                          </button>
                          {teachers && !t && (
                            <div className={`${styles.roleTag} ${styles.roleOriginal}`}>{ambiguousName(p.name, hom) ? (sharedCount(p.name) > 0 ? `⚠ 같은 이름, ${sharedCount(p.name)}분께 함께` : '같은 이름, 누구인지 모름') : homonymOf(p.name).kind === 'unknown' ? '같은 이름, 누구인지 모름' : sameNameCount(p.name) > 1 ? `같은 이름 ${sameNameCount(p.name)}명` : '계정 못 찾음'}</div>
                          )}
                        </td>
                        <td style={{ fontSize: 13, wordBreak: 'keep-all', overflowWrap: 'break-word' }}>
                          {p.duties.map((d) => (
                            <div key={d.text}>
                              <div>{d.text}</div>
                              {partnerText(d) && <div className={styles.muted}>{partnerText(d)}</div>}
                            </div>
                          ))}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <div>
              {personal !== 'none' && (
                <TextField
                  label="개인 채팅에 덧붙일 말(선택)"
                  multiline
                  autoAdjustHeight
                  value={extra}
                  onChange={(_, v) => setExtra(v || '')}
                  placeholder="예: 감독 전 8시 10분까지 고사본부에 모여 주세요."
                  styles={{ root: { marginBottom: 8 } }}
                />
              )}
              {cur && (
                <React.Fragment>
                  <div className={styles.muted}>미리 보기({cur.name} 선생님께 가는 채팅)</div>
                  <div className={styles.chatBubble}>
                    <div dangerouslySetInnerHTML={{ __html: safeChatHtml(htmlFor(cur, personal)) }} />
                  </div>
                </React.Fragment>
              )}
            </div>
          </div>
        </div>
      )}

      {plan && file && (
        <div className={styles.section}>
          <h3 className={styles.h3}>3. 보내기</h3>
          <div className={styles.ccSummary} style={{ alignItems: 'flex-start' }}>
            <div>
              <ChoiceGroup
                label="선생님 개인 채팅"
                selectedKey={personal}
                onChange={(_, o) => o && setPersonal(o.key as When)}
                options={[
                  { key: 'morning', text: '시험 날 예약' },
                  { key: 'now', text: '지금 바로 보내기' },
                  { key: 'none', text: '보내지 않기' }
                ]}
              />
              {personal === 'morning' && (
                <div style={{ marginTop: 6 }}>
                  <TimePick label="개인 채팅 예약 시각" value={personalTime} onChange={setPersonalTime} min={reserveMin} disabled={noTimeLeft} fallback={DEFAULT_TIME} />
                  {noTimeLeft && <p className={styles.badText}>{noTimeLeftText(true, chWhen === 'morning')}</p>}
                </div>
              )}
            </div>
            <div>
              <ChoiceGroup
                label="채널에 감독배정표 올리기"
                selectedKey={chWhen}
                onChange={(_, o) => o && setChWhen(o.key as When)}
                options={[
                  { key: 'morning', text: '시험 날 예약(파일 링크)' },
                  { key: 'now', text: '지금 바로 올리기(첨부파일)' },
                  { key: 'none', text: '올리지 않기' }
                ]}
              />
              {chWhen === 'morning' && (
                <div style={{ marginTop: 6 }}>
                  <TimePick label="채널 게시 예약 시각" value={chTime} onChange={setChTime} min={reserveMin} disabled={noTimeLeft} fallback={DEFAULT_TIME} />
                  {/* 개인 채팅도 예약이면 안내는 그 아래 한 번만(R11U-4) */}
                  {noTimeLeft && personal !== 'morning' && <p className={styles.badText}>{noTimeLeftText(false, true)}</p>}
                </div>
              )}
            </div>
          </div>
          <div className={styles.ccSummary} style={{ alignItems: 'flex-start' }}>
            <div>
              <Checkbox
                label="개인 채팅에도 감독배정표 파일 붙이기"
                checked={attachPersonal}
                disabled={personal === 'none'}
                onChange={(_, v) => setAttachPersonal(!!v)}
              />
              <p className={styles.muted} style={{ margin: '4px 0 0 26px' }}>
                예약 채팅은 자동 보내기가 보내서 파일 카드 대신 눌러서 여는 📎 링크로 붙습니다.
              </p>
            </div>
            <div>
              <Checkbox label="채널 구성원도 보기만 가능(편집 못 함)" checked={readOnly} onChange={(_, v) => setReadOnly(!!v)} />
              <p className={styles.muted} style={{ margin: '4px 0 0 26px' }}>
                올린 파일은 학교 구성원 누구나 링크로 열 수 있고(보기 가능), 켜 두면 팀 구성원 그룹도 이 파일만 보기 가능으로 바꿉니다. 소유자는 그대로 편집할 수 있습니다.
              </p>
            </div>
          </div>
          {chWhen !== 'none' && (
            <div style={{ margin: '8px 0' }}>
              <TextField label="알림 제목(배너)" value={subject} onChange={(_, v) => setSubject(v || '')} />
              <div
                {...dropProps}
                className={`${styles.drop} ${styles.dropSmall} ${imgOver ? styles.active : ''}`}
                style={{ margin: '8px 0 4px', display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap', justifyContent: 'flex-start' }}
              >
                <span style={{ fontWeight: 600 }}>🖼️ 배경 이미지(선택)</span>
                <span className={styles.muted}>그림을 여기로 끌어다 놓거나</span>
                <label className={styles.enBtn}>
                  {image ? '다른 그림 고르기' : '그림 고르기'}
                  <input
                    type="file"
                    accept="image/*"
                    style={{ display: 'none' }}
                    onChange={(ev) => {
                      const f = ev.target.files && ev.target.files[0];
                      ev.target.value = '';
                      loadImage(f || undefined).catch(() => undefined);
                    }}
                  />
                </label>
                {image && (
                  <React.Fragment>
                    <span className={styles.muted}>{image.name}</span>
                    <button type="button" className={styles.enBtn} onClick={() => setImage(undefined)}>
                      ✕ 빼기
                    </button>
                  </React.Fragment>
                )}
              </div>
              {imgErr && <div className={styles.badText}>{imgErr}</div>}
              <TextField label="채널 알림에 덧붙일 말(선택)" multiline autoAdjustHeight value={chExtra} onChange={(_, v) => setChExtra(v || '')} />
              <div className={styles.muted} style={{ marginTop: 12 }}>
                미리 보기(채널에 올라갈 알림)
              </div>
              <div className={styles.chatBubble}>
              {subject.trim() && (
                <div
                  {...dropProps}
                  title="그림을 끌어다 놓으면 배경 이미지가 됩니다"
                  style={{
                    outline: imgOver ? '2px dashed #5b5fc7' : undefined,
                    background: image ? `center / cover no-repeat url(${image.dataUrl})` : 'linear-gradient(135deg,#7f85f5,#5b5fc7)',
                    color: '#fff',
                    textShadow: image ? '0 1px 4px rgba(0,0,0,.7)' : undefined,
                    borderRadius: 6,
                    padding: '28px 14px',
                    fontWeight: 700,
                    fontSize: 18,
                    marginBottom: 8
                  }}
                >
                  {subject}
                </div>
              )}
                <div dangerouslySetInnerHTML={{ __html: safeChatHtml(channelPreview) }} />
              </div>
              {chWhen === 'morning' && (
                <p className={styles.muted}>
                  예약 게시도 알림 배너(제목 띠·배경 이미지)로 갑니다. 자동 보내기(관리자가 만든 Power Automate 흐름)에 &lsquo;Graph HTTP 요청&rsquo; 단계가 있어야 하고(⚙️ 관리 › 알림·자동화), 없거나 팀즈가 거절하면 제목을 큰 글씨로·배경 이미지는 줄여서 글로 올립니다. 예약 배너의 배경 이미지는 목록 칸 크기 때문에 조금 줄여서 담습니다.
                </p>
              )}
            </div>
          )}
          {chWhen === 'morning' && (
            <p className={styles.muted}>
              채널 예약 게시는 자동 보내기(관리자가 만든 Power Automate 흐름)에 &lsquo;채널로 보내기&rsquo; 단계가 있어야 갑니다(⚙️ 관리 › 알림·자동화 안내). 파일은 지금 채널 파일 › 감독배정표 폴더에 올라가고, 아침에 그 링크가 게시됩니다.
            </p>
          )}
          {result && (
            <MessageBar messageBarType={result.ok ? MessageBarType.success : MessageBarType.warning} isMultiline onDismiss={() => setResult(undefined)}>
              {result.text}
            </MessageBar>
          )}
          <ChoiceGroup
            label="이 날 이미 걸어 둔 감독 예약(보내기 전)이 있으면"
            selectedKey={replaceOld ? 'replace' : 'keep'}
            onChange={(_, o) => o && setReplaceOld(o.key === 'replace')}
            options={[
              { key: 'replace', text: '지우고 새로 걸기(같은 안내가 두 번 가지 않게)' },
              { key: 'keep', text: '그대로 두고 새로 더 걸기' }
            ]}
            styles={{ root: { margin: '8px 0' } }}
          />
          <PrimaryButton
            text={busy ? '진행 중...' : personal === 'morning' || chWhen === 'morning' ? '예약하기' : '보내기'}
            disabled={busy || !date || !teachers || !!teacherErr || (personal === 'none' && chWhen === 'none') || reserveBlocked}
            onClick={() => run().catch(() => undefined)}
          />
          {reserveBlocked && <span className={styles.muted}> 오늘은 더 예약할 수 없어 꺼 두었습니다(위 안내).</span>}
          {teacherErr && <span className={styles.muted}> 선생님 명단을 다시 읽은 뒤 누를 수 있습니다(위 &apos;다시 시도&apos;).</span>}
        </div>
      )}

      {/* 10회차: '예약 확인·취소'를 공용 '예약 확인·보낸 기록'으로(전체·예약 중·보냄·못 보냄, 실제 보낸 시각, 못 보낸 분께 다시 보내기) */}
      <RemindLog
        graph={graph}
        config={config}
        what="감독 예약"
        feature="exam"
        match={isExamRow}
        dateLabel="시험 날"
        date={listDate}
        setDate={setListDate}
        refreshKey={listVer}
        teachers={teachers}
        canEdit
        bulk
      />

      {chEdit && (
        <ChannelPicker
          graph={graph}
          initial={channel}
          onSave={async (ch: IChannelRef) => {
            const next = await saveSettingsAs(graph, data, { ...data.settings, exam: { ...(data.settings.exam || {}), channel: ch } }, 'exam.channel', myName);
            props.onSettings(next);
            setChEdit(false);
          }}
          onDismiss={() => setChEdit(false)}
        />
      )}
    </div>
  );
}
