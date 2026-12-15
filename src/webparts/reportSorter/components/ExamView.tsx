import * as React from 'react';
import { Checkbox, ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData, IAppSettings, isAdmin, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { offDayNote } from '../services/classChange';
import { shortName } from '../services/classify';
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
import { ExamSender, IExamItem, examChannelStopText, examTargets } from '../services/examSend';
import { dataImageTag, fitDataUrl } from '../services/chatImage';
import { IBannerImage, announcementBody, askChannelConsent, prepareBannerImage } from '../services/enrollment';
import { attachmentId } from '../services/teachers';
import { ChannelPicker } from './EnrollmentView';
import { Guide } from './Guide';
import { useConfirm } from './Confirm';
import { safeChatHtml } from './safeHtml';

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

/** 고를 수 있는 예약 시간(흐름이 10분마다 돈다) */
const TIMES: string[] = [];
for (let h = 6; h <= 18; h++) for (let m = 0; m < 60; m += 10) TIMES.push(`${h < 10 ? '0' : ''}${h}:${m ? m : '00'}`);
/** 시각은 24시간으로('07:30', '13:10') — 브라우저·언어에 따라 오전/오후가 섞이지 않게(2회차 D 낮음) */
const timeLabel = (t: string): string => {
  const [h, m] = t.split(':').map(Number);
  return `${h < 10 ? '0' : ''}${h}:${m < 10 ? '0' : ''}${m}`;
};

/** 그 시각 10분 전까지만 예약을 걸 수 있다(흐름이 놓치지 않게) */
function canReserve(date: string, time: string, today: string): boolean {
  if (date > today) return true;
  if (date < today) return false;
  const d = new Date();
  const [h, m] = time.split(':').map(Number);
  return d.getHours() * 60 + d.getMinutes() < h * 60 + m - 10;
}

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
    if ((personal === 'morning' && !canReserve(date, personalTime, today)) || (chWhen === 'morning' && !canReserve(date, chTime, today)))
      return setResult({ ok: false, text: `${examDayLabel(date)} 예약은 걸 수 없습니다(이미 지났거나 예약 시각 10분 전이 지났습니다). 시간을 늦추거나 '지금 보내기'를 골라 주세요.` });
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
    const weekend = /요일$/.test(off || '');
    // 이 날 걸어 둔 예약을 읽지 못하면 멈춘다(D-23: 빈 목록으로 보면 옛 예약을 못 지워 같은 알림이 두 번 간다)
    let old: IExamItem[];
    try {
      old = (await sender.itemsOn(date)).filter((x) => !x.sent);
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
    const ok = await ask(
      `${examDayLabel(date)} ${examName} 감독 안내를 보냅니다: ${what}.` +
        (off
          ? weekend
            ? `\n• ${examDayLabel(date)}은 ${off}입니다. 예약 알림 흐름은 주말에 돌지 않아 예약 알림이 가지 않으니 시험 날이 맞는지 확인해 주세요.`
            : `\n• ${examDayLabel(date)}은 ${off}입니다. 평일이라 예약 알림은 그대로 가니, 쉬는 날에 시험이 맞는지 확인해 주세요.`
          : '') +
        (noAccount.length ? `\n• 계정을 찾지 못해 못 보내는 분: ${noAccount.join(', ')}` : '') +
        (twins.length ? `\n• 같은 이름이 여럿이라 못 보내는 분(직접 알려 주세요): ${twins.join(', ')}` : '') +
        (nShared ? `\n• 같은 이름 선생님 칸 ${nShared}곳은 기본 이름만 적혀 같은 이름 선생님께 함께 보냅니다(메시지 끝에 안내 한 줄).` : '') +
        (lost ? `\n• ${homonymMissingMsg(lost)}.` : '') +
        (old.length
          ? replaceOld
            ? `\n• 이 날 이미 걸어 둔 감독 예약 ${old.length}건(보내기 전)은 새로 건 뒤에 지웁니다.`
            : `\n• 이 날 이미 걸어 둔 감독 예약 ${old.length}건(보내기 전)은 그대로 두고 새로 더 겁니다.`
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
      let n = 0;
      let self = false;
      const failed: string[] = [];
      /** 새로 보내지 못한 사람(이메일). 이분들의 이전 예약은 지우지 않는다 */
      const failedEmails: string[] = [];
      let channelDone = chWhen === 'none';
      if (personal !== 'none')
        for (const { p, t, shared } of targets) {
          if (!t) continue;
          const note = shared ? homonymSentNote(shared.sent, shared.missing) : '';
          const html = note ? `${htmlFor(p, personal, fileUrl)}<p>${note}</p>` : htmlFor(p, personal, fileUrl);
          try {
            if (personal === 'morning')
              await sender.add({ Title: examTitle(date, t.email), NotifyDate: date, ToEmail: t.email, Message: html, Sent: false, Sender: myName }, personalTime);
            else if (t.id !== data.me.id) await graph.sendOneOnOne(data.me.id, t.id, html);
            else {
              // 나 자신에게는 보내지 않는다(보낸 수에 넣지 않고 따로 적음, D-38)
              self = true;
              continue;
            }
            n++;
          } catch {
            failed.push(p.name);
            failedEmails.push(t.email.toLowerCase());
          }
        }
      if (chWhen !== 'none' && channel && uploaded) {
        const base = { appName: props.appName, date, examName, fileName: uploaded.name, fileUrl: fileUrl || uploaded.webUrl, count: n, extra: chExtra, by: myName };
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
          await sender.add(
            {
              Title: examChannelTitle(date),
              NotifyDate: date,
              ToEmail: channelTarget(channel.teamId, channel.channelId),
              Message: examChannelHtml({ ...base, title, imagesHtml }),
              Sent: false,
              Sender: myName
            },
            chTime,
            body
          );
        } else {
          const r = await sender.postNow(channel, examChannelHtml(base), uploaded, { title: subject.trim() || undefined, image });
          if (image && r !== 'bannerImage') warn.push('Teams가 배경 이미지 배너를 받아 주지 않아 그림을 글 안에 넣었습니다.');
        }
        channelDone = true;
      }
      // 이전 예약은 새 예약·보내기가 된 뒤에 지운다(중간에 실패해도 예약이 사라지지 않게).
      // 새로 못 보낸 분·못 올린 채널 게시의 이전 예약은 그대로 둔다
      if (replaceOld) {
        const keep = old.filter((x) => (x.channel ? !channelDone : failedEmails.indexOf(x.to.toLowerCase()) >= 0));
        const notRemoved: string[] = [];
        for (const x of old) {
          if (keep.indexOf(x) >= 0) continue;
          try {
            await sender.remove(x.id);
          } catch {
            notRemoved.push(x.channel ? '채널 게시' : x.to);
          }
        }
        if (keep.length) warn.push(`새로 걸지 못한 ${keep.length}건은 이전 예약을 그대로 두었습니다.`);
        if (notRemoved.length) warn.push(`이전 예약 ${notRemoved.length}건을 지우지 못했습니다. 아래 예약 목록에서 지워 주세요(두 번 갈 수 있음).`);
      }
      audit('exam', personal === 'morning' ? '감독 안내 예약' : '감독 안내 보냄', n, `${date} ${examName}`);
      setResult({
        ok: !failed.length && !missing.length && !warn.length,
        text:
          `${personal === 'morning' ? '예약했습니다' : '보냈습니다'}: 개인 ${n}명${self ? '(본인 제외)' : ''}` +
          (chWhen === 'none' ? '' : `, 채널 ${chWhen === 'morning' ? '게시 예약' : '게시'}(파일은 채널 파일 › 감독배정표 폴더에 올림)`) +
          '.' +
          (noAccount.length ? ` 계정을 못 찾은 분: ${noAccount.join(', ')}.` : '') +
          (twins.length ? ` 같은 이름이 여럿이라 못 보낸 분: ${twins.join(', ')}.` : '') +
          (failed.length ? ` 실패: ${failed.join(', ')}.` : '') +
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
                <Dropdown
                  label="개인 채팅 예약 시간"
                  selectedKey={personalTime}
                  options={TIMES.map((t) => ({ key: t, text: timeLabel(t) }))}
                  onChange={(_, o) => o && setPersonalTime(String(o.key))}
                  styles={{ root: { width: 150, marginTop: 6 } }}
                />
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
                <Dropdown
                  label="채널 게시 예약 시간"
                  selectedKey={chTime}
                  options={TIMES.map((t) => ({ key: t, text: timeLabel(t) }))}
                  onChange={(_, o) => o && setChTime(String(o.key))}
                  styles={{ root: { width: 150, marginTop: 6 } }}
                />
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
                예약 채팅은 흐름이 보내서 파일 카드 대신 눌러서 여는 📎 링크로 붙습니다.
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
                  예약 게시도 알림 배너(제목 띠·배경 이미지)로 갑니다. 예약 알림 흐름에 &lsquo;Graph HTTP 요청&rsquo; 단계가 있어야 하고(⚙️ 관리 › 알림·자동화), 없거나 Teams가 거절하면 제목을 큰 글씨로·배경 이미지는 줄여서 글로 올립니다. 예약 배너의 배경 이미지는 목록 칸 크기 때문에 조금 줄여서 담습니다.
                </p>
              )}
            </div>
          )}
          {chWhen === 'morning' && (
            <p className={styles.muted}>
              채널 예약 게시는 예약 알림 흐름에 &lsquo;채널로 보내기&rsquo; 단계가 있어야 갑니다(⚙️ 관리 › 알림·자동화 안내). 파일은 지금 채널 파일 › 감독배정표 폴더에 올라가고, 아침에 그 링크가 게시됩니다.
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
            disabled={busy || !date || !teachers || !!teacherErr || (personal === 'none' && chWhen === 'none')}
            onClick={() => run().catch(() => undefined)}
          />
          {teacherErr && <span className={styles.muted}> 선생님 명단을 다시 읽은 뒤 누를 수 있습니다(위 &apos;다시 시도&apos;).</span>}
        </div>
      )}

      <ReservedList sender={sender} date={listDate} setDate={setListDate} ver={listVer} teachers={teachers} ask={ask} />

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

/** 이 날 걸어 둔 감독 예약: 내용 보기, 골라 취소 */
function ReservedList(p: {
  sender: ExamSender;
  date: string;
  setDate: (d: string) => void;
  ver: number;
  teachers: ITeacher[] | undefined;
  ask: (m: string, ok?: string) => Promise<boolean>;
}): React.ReactElement {
  const [items, setItems] = React.useState<IExamItem[] | string | undefined>();
  const [picked, setPicked] = React.useState<string[]>([]);
  const [open, setOpen] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [err, setErr] = React.useState<string | undefined>();
  const load = React.useCallback(() => {
    setItems(undefined);
    setPicked([]);
    if (!p.date) return setItems([]);
    p.sender
      .itemsOn(p.date)
      .then(setItems)
      .catch((e) => setItems(friendlyError(e)));
  }, [p.sender, p.date, p.ver]);
  React.useEffect(load, [load]);
  const list = Array.isArray(items) ? items.slice().sort((a, b) => (a.channel === b.channel ? 0 : a.channel ? -1 : 1)) : [];
  const nameOf = (x: IExamItem): string => {
    if (x.channel) return '📢 채널 게시';
    const t = (p.teachers || []).find((y) => y.email.toLowerCase() === x.to.toLowerCase());
    return t ? shortName(t.name) : x.to;
  };
  const openIds = list.filter((x) => !x.sent).map((x) => x.id);
  const sentIds = list.filter((x) => x.sent).map((x) => x.id);
  const allIds = list.map((x) => x.id);
  const pickedSent = picked.filter((id) => sentIds.indexOf(id) >= 0).length;
  const pickedOpen = picked.length - pickedSent;
  const cancel = async (ids: string[]): Promise<void> => {
    if (!ids.length) return;
    const s = ids.filter((id) => sentIds.indexOf(id) >= 0).length;
    const o = ids.length - s;
    const ask = p.ask as (m: string, ok?: string, opts?: { cancelText?: string }) => Promise<boolean>;
    const ok = o
      ? await ask(
          `보내기 전 감독 예약 ${o}건을 취소합니다. 취소한 예약은 가지 않습니다.` +
            (s ? `\n• 보낸 기록 ${s}건은 목록에서 지웁니다(이미 간 채팅·채널 글은 Teams에 그대로 남습니다).` : ''),
          '예약 취소하기',
          { cancelText: '닫기' }
        )
      : await ask(`감독 보낸 기록 ${s}건을 목록에서 지웁니다.\n• 이미 간 채팅·채널 글은 Teams에 그대로 남습니다.`, '지우기');
    if (!ok) return;
    setBusy(true);
    setErr(undefined);
    let done = 0;
    try {
      for (const id of ids) {
        await p.sender.remove(id);
        done++;
      }
      audit('exam', s && !o ? '감독 보낸 기록 지우기' : '감독 예약 취소', ids.length, p.date);
    } catch (e) {
      // 일부만 취소됐을 수 있다: 몇 건까지 됐는지 알리고 목록을 다시 읽는다(D-24)
      setErr(`${ids.length}건 중 ${done}건만 ${o ? '취소' : '지우기'}하고 멈췄습니다(${friendlyError(e)}). 목록을 다시 읽었으니 남은 것을 다시 골라 주세요.`);
    } finally {
      setBusy(false);
      load();
    }
  };
  return (
    <div className={styles.section}>
      <h3 className={styles.h3}>⏰ 예약 확인·취소</h3>
      {err && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      <div className={styles.ccSummary} style={{ alignItems: 'flex-end' }}>
        <TextField label="시험 날" type="date" value={p.date} onChange={(_, v) => p.setDate(v || '')} styles={{ root: { width: 170 } }} />
        <DefaultButton text="🔄 새로 고침" onClick={load} />
        <DefaultButton
          text={
            !picked.length
              ? '고른 것 취소·지우기'
              : pickedSent && pickedOpen
                ? `고른 ${picked.length}건 취소·지우기`
                : pickedSent
                  ? `고른 보낸 기록 ${pickedSent}건 지우기`
                  : `고른 ${pickedOpen}건 취소`
          }
          disabled={busy || !picked.length}
          onClick={() => cancel(picked)}
        />
        <DefaultButton text="이 날 예약 모두 취소" disabled={busy || !openIds.length} onClick={() => cancel(openIds)} />
        <DefaultButton text={`보낸 기록 모두 지우기${sentIds.length ? `(${sentIds.length})` : ''}`} disabled={busy || !sentIds.length} onClick={() => cancel(sentIds)} />
      </div>
      {items === undefined && <Spinner size={SpinnerSize.small} label="예약을 읽는 중..." />}
      {typeof items === 'string' && <MessageBar messageBarType={MessageBarType.warning}>예약을 읽지 못했습니다: {items}</MessageBar>}
      {Array.isArray(items) && !items.length && <p className={styles.muted}>이 날 걸어 둔 감독 예약이 없습니다.</p>}
      {list.length > 0 && (
        <div className={styles.tableWrap}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th style={{ width: 32 }}>
                  <Checkbox
                    ariaLabel="모두 고르기"
                    disabled={!allIds.length}
                    checked={allIds.length > 0 && picked.length === allIds.length}
                    onChange={(_, c) => setPicked(c ? allIds.slice() : [])}
                  />
                </th>
                <th>받는 곳</th>
                <th>상태</th>
                <th>내용</th>
              </tr>
            </thead>
            <tbody>
              {list.map((x) => (
                <React.Fragment key={x.id}>
                  <tr>
                    <td>
                      <Checkbox
                        ariaLabel={`${nameOf(x)} 고르기`}
                        checked={picked.indexOf(x.id) >= 0}
                        onChange={(_, c) => setPicked((v) => (c ? v.concat(x.id) : v.filter((y) => y !== x.id)))}
                      />
                    </td>
                    <td style={{ whiteSpace: 'nowrap' }}>{nameOf(x)}</td>
                    <td>
                      {x.failed ? (
                        <span className={`${styles.roleTag} ${styles.roleFailed}`} title={`흐름이 보내지 못했습니다(${x.failed}). Power Automate 실행 기록에서 까닭을 볼 수 있습니다.`}>
                          {x.sent ? `⚠ 안 감(${x.tries || 3}번 실패)` : `⚠ 다시 시도 중(${x.tries || 1}/3)`}
                        </span>
                      ) : (
                        <span className={`${styles.roleTag} ${x.sent ? styles.roleHomeroom : ''}`}>{x.sent ? '보냄' : '보내기 전'}</span>
                      )}{' '}
                      <span className={styles.muted}>{timeLabel(x.time || DEFAULT_TIME)}</span>
                    </td>
                    <td>
                      <button type="button" className={styles.dutyBtn} onClick={() => setOpen(open === x.id ? undefined : x.id)}>
                        {open === x.id ? '접기' : '메시지 보기'}
                      </button>
                    </td>
                  </tr>
                  {open === x.id && (
                    <tr>
                      <td />
                      <td colSpan={3}>
                        <div className={styles.chatBubble}>
                          <div dangerouslySetInnerHTML={{ __html: safeChatHtml(x.message) }} />
                        </div>
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}
