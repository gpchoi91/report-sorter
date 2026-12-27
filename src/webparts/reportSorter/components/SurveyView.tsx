import * as React from 'react';
import { classFolderPath } from '../services/classFolder';
import { safeUrl } from '../services/safeUrl';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { chatFailText, mayHaveArrived, maybeAskText } from '../services/limits';
import { classKey, currentSchoolYear, sanitizeName, shortName, toClassCode } from '../services/classify';
import { excelOpenProblem } from '../services/excelSplit';
import { IPlainSheet, readSheets } from '../services/plainXlsx';
import { splitDetail, withDetail } from '../services/errorDetail';
import {
  ISurveyParse,
  classWorkbook,
  findTable,
  missingText,
  outsideResponses,
  parseResponses,
  placeExtra,
  pct,
  summarize,
  summaryWorkbook,
  surveyChatHtml,
  surveyNameOf,
  checkLines
} from '../services/survey';
import { XLSX_TYPE, safeFileName, saveBlob } from '../services/download';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { BUSY_STOP_MSG, THROTTLE_STOP, isBusyError } from '../services/sendLoop';
import { FeatureIntro, Guide, FeatureTitle } from './Guide';

import { featureLink } from '../services/enrollment';
import { ExternalLink } from './ExternalLink';
import type { IWorkPicked } from './TeamsWork';
import { BookPick, QuizStatus, UnknownPick } from './TeamsQuiz';
import { IAnswerBook, checkQuiz, readBook } from '../services/teamsQuiz';

interface IProps {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  appName: string;
  appLink?: string;
  /** 보고서 올리기 안의 탭으로 열림(제목·소개 없이) */
  embedded?: boolean;
  /** 팀즈 과제(퀴즈)로 열림: 내려받은 응답 엑셀을 올리거나 원드라이브·쉐어포인트에서 고르고, 과제를 받은 학생만 센다 */
  quiz?: IWorkPicked;
  /** 보내는 중인지(바깥 '다른 과제 고르기'를 막을 때) */
  onBusy?: (busy: boolean) => void;
}

interface ISent {
  fileUrl?: string;
  folderUrl?: string;
  chat: 'ok' | 'self' | 'fail' | 'none';
  error?: string;
}

type Level = 'info' | 'ok' | 'warn' | 'error';

const GRADES = [1, 2, 3];

export function SurveyView(props: IProps): React.ReactElement {
  const { graph, config, data, quiz, onBusy } = props;
  const [file, setFile] = React.useState<{ name: string; buf: ArrayBuffer }>();
  const [parse, setParse] = React.useState<ISurveyParse>();
  const [title, setTitle] = React.useState('');
  /** 고른 응답 엑셀(퀴즈) */
  const [book, setBook] = React.useState<IAnswerBook>();
  /** 학생 명단에 없는 답을 보낼 반(퀴즈): 엑셀 줄 → 'g-c' */
  const [placed, setPlaced] = React.useState<{ [line: number]: string }>({});
  const [grades, setGrades] = React.useState<number[]>([]);
  const [off, setOff] = React.useState<string[]>([]);
  const [withMissing, setWithMissing] = React.useState(true);
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState<string>();
  // 반별로 보내는 동안 창을 닫으면 일부 반만 가니 한 번 묻는다(M-29)
  // 퀴즈는 보고서 올리기 화면 안에 남아 있어 그 화면과 같은 이름으로(탭을 오가도 묻지 않음)
  useLeaveGuard(!!busy, quiz ? 'upload' : 'sending');
  React.useEffect(() => onBusy && onBusy(!!busy), [busy]);
  const [error, setError] = React.useState<string>();
  const [log, setLog] = React.useState<{ text: string; level: Level }[]>([]);
  const [sent, setSent] = React.useState<{ [k: string]: ISent }>({});
  // 보내기 전에 적은 말이나 손으로 정한 반이 있으면 떠날 때 묻는다
  useLeaveGuard(!Object.keys(sent).length && (!!note.trim() || (!!parse && (off.length > 0 || Object.keys(placed).length > 0))) && 'dirty', quiz ? 'upload' : 'sending');
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const [confirm, confirmEl] = useConfirm();

  const check = React.useMemo(() => (parse && quiz ? checkQuiz(parse, quiz.result, data.students) : undefined), [parse, quiz, data]);
  // 퀴즈는 과제를 받은 학생만 센다(수업을 듣지 않는 학생이 '안 낸 학생'으로 담임께 가지 않게)
  const list = React.useMemo(
    () => (!parse ? [] : check ? placeExtra(summarize(parse, check.roster, data.homerooms, GRADES), parse, placed, data.homerooms) : summarize(parse, data.students, data.homerooms, grades)),
    [parse, check, data, grades, placed]
  );
  const chosen = list.filter((s) => off.indexOf(classKey(s.grade, s.cls)) < 0);
  const total = list.reduce((a, s) => a + s.total, 0);
  const got = list.reduce((a, s) => a + s.responses.length, 0);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();
  const outside = parse ? outsideResponses(parse) : [];
  const mismatched = parse ? parse.mismatched : [];
  const safeTitle = sanitizeName(title.trim());

  const open = async (f: { name: string; arrayBuffer: () => Promise<ArrayBuffer> }, picked?: IAnswerBook): Promise<void> => {
    setError(undefined);
    setSent({});
    setLog([]);
    let b = picked;
    if (!/\.(xlsx|xlsm|xls)$/i.test(f.name)) {
      setError('엑셀 파일(.xlsx)만 올릴 수 있습니다. Forms에서 받은 응답 엑셀을 골라 주세요.');
      return;
    }
    setBusy('엑셀을 읽는 중...');
    try {
      let buf: ArrayBuffer;
      if (picked) {
        const r = await readBook(graph, picked);
        buf = r.data;
        b = r.book;
      } else buf = await f.arrayBuffer();
      let sheets: IPlainSheet[];
      try {
        sheets = await readSheets(f.name, buf);
      } catch (e) {
        // .xls 안내처럼 앱이 만든 한국어 문구는 그대로, 영어 원문은 파일 앞부분으로 짐작한 까닭과 함께 '관리자용 자세히'로
        const msg = (e as Error).message || '';
        setError(/[가-힣]/.test(msg) ? msg : withDetail(excelOpenProblem(f.name, buf).replace('이라 반별로 나눌 수 없습니다', '이라 읽을 수 없습니다'), msg));
        setParse(undefined);
        setFile(undefined);
        return;
      }
      const table = findTable(sheets);
      if (!table) throw new Error("응답 표를 찾지 못했습니다. 첫 줄에 'ID·전자 메일·이름'이나 '학번' 같은 머리글이 있는 Forms 응답 엑셀인지 확인해 주세요.");
      if (!table.rows.length) throw new Error('응답이 아직 하나도 없습니다. Forms에 응답이 들어온 뒤 다시 받아 주세요.');
      const p = parseResponses(table, data.students);
      setFile({ name: f.name, buf });
      setParse(p);
      setBook(b);
      setPlaced({});
      // 다시 읽을 때 고쳐 적은 이름이 되돌아가지 않게
      if (!quiz) setTitle(surveyNameOf(f.name));
      else if (!parse) setTitle(quiz.assignment.title === '(제목 없음)' ? surveyNameOf(f.name) : quiz.assignment.title);
      setGrades(GRADES.filter((g) => p.matched.some((r) => r.grade === g && !r.outside)));
      setOff([]);
    } catch (e) {
      setParse(undefined);
      setFile(undefined);
      setError(friendlyError(e));
    } finally {
      setBusy(undefined);
    }
  };

  const reset = (): void => {
    setFile(undefined);
    setParse(undefined);
    setBook(undefined);
    // 앞 설문에 이미 보낸 말이 다음 설문을 받는 담임 선생님께 가지 않게(R5E-2)
    if (Object.keys(sent).length) setNote('');
    setSent({});
    setLog([]);
    setError(undefined);
  };
  const pick = (b: IAnswerBook): void => {
    open({ name: b.name, arrayBuffer: () => Promise.reject(new Error('')) }, b).catch(() => undefined);
  };

  const downloadSummary = async (): Promise<void> => {
    if (!parse) return;
    const buf = await summaryWorkbook(title || '설문', parse, list);
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(title || '설문')}_반별 응답 현황.xlsx`);
  };

  /** 응답이 끊겨 담임 선생님이 이미 받았을 수 있는 반 → 그때 보낸 이름(다시 보내기 전에 묻는다) */
  const unsure = React.useRef<{ [k: string]: string }>({});
  const send = async (): Promise<void> => {
    if (!parse || !title.trim()) return;
    const name = safeTitle;
    if (!name) {
      setError('이름에 쓸 수 없는 글자만 있습니다. 글자나 숫자를 넣어 주세요.');
      return;
    }
    const targets = chosen.filter((s) => s.responses.length || s.missing.length || s.check.length || (s.extra || []).length);
    const again = Object.keys(sent).some((k) => sent[k].chat === 'ok');
    // 지난번에 응답이 끊겨 이미 받았을 수 있는 반(R3G-1)
    const cut = targets.filter((s) => unsure.current[classKey(s.grade, s.cls)] === name).map((s) => `${s.grade}-${s.cls}`);
    const ok = await confirm(
      (check ? `엑셀에 모인 답 ${check.rows}건${check.last ? `(마지막 답 ${check.last})` : ''}으로 보냅니다.\n` : '') +
        (check && check.behind.length ? `⚠ 팀즈에 냈는데 엑셀에 답이 없는 학생이 ${check.behind.length}명 있습니다.\n` : '') +
      `${targets.length}개 반에 '${name}' 반별 응답 엑셀을 저장하고 담임 선생님께 1:1 채팅으로 알립니다.\n` +
        `• 같은 ${quiz ? '활동명' : '설문 이름'}이면 반 파일을 새 응답으로 바꾸고, 이미 받은 반에도 채팅이 다시 갑니다.` +
        (again ? '\n• 실패한 반만 다시 보내려면 표에서 그 반만 골라 주세요.' : '') +
        (cut.length ? `\n• ⚠ ${maybeAskText(cut, ' 담임 선생님')}` : ''),
      cut.length ? '그래도 보내기' : '저장하고 보내기'
    );
    if (!ok) return;
    const year = currentSchoolYear();
    // 같은 퀴즈를 분반마다 다른 팀에 냈을 때, 한 반 파일을 서로 덮어쓰지 않게 팀 이름을 붙인다
    const part = quiz ? ` (${sanitizeName(quiz.team.displayName).slice(0, 40).trim() || quiz.team.id.slice(0, 8)})` : '';
    const out: { [k: string]: ISent } = {};
    const lines: { text: string; level: Level }[] = [];
    const add = (text: string, level: Level = 'info'): void => {
      lines.push({ text, level });
      setLog(lines.slice());
    };
    setError(undefined);
    let chats = 0;
    // 요청이 많다는 답(429·503)이 잇달아 오면 남은 반은 건너뛴다(M-30)
    let busyRun = 0;
    const seen = (e?: unknown): void => {
      busyRun = e !== undefined && isBusyError(e) ? busyRun + 1 : 0;
    };
    for (let i = 0; i < targets.length; i++) {
      const s = targets[i];
      const k = classKey(s.grade, s.cls);
      const label = `${s.grade}학년 ${s.cls}반`;
      if (busyRun >= THROTTLE_STOP) {
        targets.slice(i).forEach((x) => (out[classKey(x.grade, x.cls)] = { chat: 'none', error: '요청이 많아 보내지 않음' }));
        add(`${BUSY_STOP_MSG} 보내지 않은 반: ${targets.slice(i).map((x) => `${x.grade}-${x.cls}`).join(', ')}`, 'error');
        setSent({ ...out });
        break;
      }
      setBusy(`${label} 저장하는 중... (${i + 1}/${targets.length})`);
      const hr = s.teacher;
      if (!hr) {
        out[k] = { chat: 'none', error: '담임 명단에 없는 반' };
        add(`${label}: 담임 명단에 없는 반이라 건너뜁니다.`, 'warn');
        setSent({ ...out });
        continue;
      }
      const r: ISent = { chat: 'none' };
      out[k] = r;
      try {
        const path = `${await classFolderPath(graph, data.driveId, config.rootFolder, year, hr)}/${name}`;
        const folder = await graph.ensureFolder(data.driveId, path);
        r.folderUrl = folder.webUrl;
        const buf = await classWorkbook(name, parse.table.header, s);
        const up = await graph.upload(data.driveId, `${path}/${name}_${toClassCode(s.grade, s.cls)}${part}.xlsx`, buf, 'replace');
        r.fileUrl = up.webUrl;
        add(`${label}: 응답 ${s.responses.length}명 · 미응답 ${s.missing.length}명 파일 저장`, 'ok');
        seen();
      } catch (e) {
        seen(e);
        r.error = `저장 실패: ${friendlyError(e)}`;
        add(`${label}: 파일을 저장하지 못했습니다 (${friendlyError(e)})`, 'error');
        setSent({ ...out });
        continue;
      }
      if (hr.teacherEmail && hr.teacherEmail.toLowerCase() === myMail) {
        r.chat = 'self';
        add(`${label}: 선생님 반이라 채팅은 보내지 않았습니다.`);
      } else {
        let posting = false;
        try {
          const user = await graph.findUser(hr.teacherEmail, hr.teacherName);
          if (!user) throw new Error('담임 계정을 찾지 못함');
          posting = true;
          await graph.sendOneOnOne(
            data.me.id,
            user.id,
            surveyChatHtml({ title: name, s, sender: shortName(data.me.displayName), fileUrl: r.fileUrl, folderUrl: r.folderUrl, withMissing, note, quiz: !!quiz, appName: props.appName, appLink: featureLink(props.appLink, 'homeroom') })
          );
          r.chat = 'ok';
          delete unsure.current[k];
          chats++;
          seen();
          add(`${label}: ${hr.teacherName} 선생님께 채팅 보냄`, 'ok');
        } catch (e) {
          seen(e);
          r.chat = 'fail';
          if (posting && mayHaveArrived(e)) unsure.current[k] = name;
          const why = posting ? chatFailText(e) : friendlyError(e);
          r.error = `알림 실패: ${why}`;
          add(`${label}: 채팅을 보내지 못했습니다 (${why})`, 'warn');
        }
      }
      setSent({ ...out });
    }
    setBusy(undefined);
    audit('survey', quiz ? '팀즈 퀴즈 답 보냄' : '설문 결과 보냄', chats, name.slice(0, 40));
    const failed = Object.keys(out).filter((k) => out[k].error).length;
    add(failed ? `끝났습니다. ${failed}개 반은 위 표의 빨간 글씨를 확인해 주세요.` : `끝났습니다. ${targets.length}개 반 모두 저장했습니다.`, failed ? 'warn' : 'ok');
  };

  const toggleAll = (on: boolean): void => setOff(on ? [] : list.map((s) => classKey(s.grade, s.cls)));

  return (
    <div>
      {!props.embedded && <FeatureTitle feature="survey" icon="📊" name="설문 결과 모으기" />}
      {!props.embedded && <FeatureIntro feature="survey" />}
      {!quiz && <Guide id="survey" />}

      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>
          {splitDetail(error).text}
          {splitDetail(error).detail && (
            <details>
              <summary>관리자용 자세히</summary>
              {splitDetail(error).detail}
            </details>
          )}
        </MessageBar>
      )}

      {quiz && !parse && !busy && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            <span className={styles.badge}>1</span> 답이 모인 엑셀 고르기
          </div>
          <BookPick graph={graph} teamId={quiz.team.id} assignmentId={quiz.assignment.id} title={quiz.assignment.title} onPick={pick} onFile={(f) => open(f).catch(() => undefined)} />
        </div>
      )}
      {!quiz && !parse && (
        <div
          className={`${styles.drop} ${dragOver ? styles.active : ''}`}
          role="button"
          tabIndex={0}
          onClick={() => !busy && inputRef.current?.click()}
          onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            const f = e.dataTransfer.files[0];
            if (f && !busy) open(f).catch(() => undefined);
          }}
        >
          <div className={styles.dropIcon}>{dragOver ? '📥' : '📊'}</div>
          <div>
            <b>Forms 응답 엑셀을 여기로 끌어 놓으세요</b>
          </div>
          <div className={styles.muted}>또는 눌러서 파일 고르기 · .xlsx</div>
        </div>
      )}
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          if (f) open(f).catch(() => undefined);
        }}
      />
      {busy && <Spinner size={SpinnerSize.medium} label={busy} />}

      {parse && file && (
        <>
          <div className={styles.section}>
            <div className={styles.row} style={{ alignItems: 'center', justifyContent: 'space-between' }}>
              <span>
                📄 <b>{file.name}</b> <span className={styles.muted}>· 시트 &lsquo;{parse.table.sheet}&rsquo; · 응답 {parse.table.rows.length}건</span>
              </span>
              <DefaultButton text={quiz ? '다른 엑셀 고르기' : '다른 파일 올리기'} iconProps={{ iconName: 'OpenFile' }} disabled={!!busy} onClick={() => { reset(); if (!quiz) inputRef.current?.click(); }} />
            </div>
            {check && (
              <QuizStatus
                book={book}
                check={check}
                sentCount={Object.keys(quiz!.result.sent).length}
                strangers={quiz!.result.unknown.filter((u) => u.state === 'in').length}
                disabled={!!busy}
                onReload={() => book && pick(book)}
              />
            )}
            <div className={styles.stats} style={{ marginTop: 12 }}>
              <Stat icon="🧑‍🎓" value={`${got}/${total}`} label={`응답한 학생 (${pct(got, total)}%)`} />
              <Stat icon="⏳" value={String(total - got)} label="아직 안 한 학생" />
              <Stat icon="🏫" value={String(list.length)} label="반" />
              <Stat icon="❔" value={String(parse.unknown.length)} label="학생을 찾지 못한 응답" />
            </div>
            {parse.cols.email < 0 && parse.cols.id < 0 && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                메일 칸과 학번 칸이 없어 이름으로만 학생을 찾았습니다. 이름이 같은 학생은 찾지 못합니다. 다음 설문에는 &lsquo;학번&rsquo; 질문을 넣거나 학교 계정으로만 응답하게 해 주세요.
              </MessageBar>
            )}
            {quiz && parse.unknown.length + outside.length > 0 && (
              <UnknownPick
                rows={parse.unknown.concat(outside)}
                homerooms={data.homerooms}
                placed={placed}
                disabled={!!busy}
                onChange={(line, k) => setPlaced({ ...placed, [line]: k })}
              />
            )}
            {(parse.unknown.length > 0 || parse.duplicates.length > 0) && (
              <details className={styles.muted} style={{ marginTop: 8 }}>
                <summary>
                  학생을 찾지 못한 응답 {parse.unknown.length}건 · 같은 학생이 다시 낸 응답 {parse.duplicates.length}건(가장 늦게 낸 것만 셈)
                </summary>
                <ul>
                  {parse.unknown.slice(0, 50).map((r) => (
                    <li key={`u${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.who}
                    </li>
                  ))}
                  {parse.duplicates.slice(0, 50).map((r) => (
                    <li key={`d${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.who} (앞선 응답)
                    </li>
                  ))}
                </ul>
                <p>
                  선생님 응답이나 학교 밖 계정은 학생을 찾지 못합니다. 이런 응답은 <b>반별 응답 현황 엑셀</b>의 &lsquo;확인 못 한 응답&rsquo; 시트에 따로 모입니다.
                </p>
              </details>
            )}
            {outside.length > 0 && (
              <details className={styles.muted} style={{ marginTop: 8 }}>
                <summary>명단에 없는 응답 {outside.length}건(반 응답으로 세지 않음)</summary>
                <ul>
                  {outside.slice(0, 50).map((r) => (
                    <li key={`o${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.who} (학번 {r.grade}-{r.cls}-{(r.student && r.student.num) || ''})
                    </li>
                  ))}
                </ul>
                <p>전학생이거나 학번을 잘못 쓴 응답일 수 있습니다. 학생 명단에 없어서 반 응답 수에 넣지 않았습니다.</p>
              </details>
            )}
            {mismatched.length > 0 && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
                <b>확인 필요 {mismatched.length}건</b>: 학번과 이름이 서로 달라 응답으로 세지 않았습니다. 미응답 명단에는 넣지 않고 담임 선생님께 확인 필요로 따로 알립니다.
                <ul className={styles.surveyCheckList}>
                  {mismatched.slice(0, 50).map((r) => (
                    <li key={`m${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.mismatch}
                    </li>
                  ))}
                </ul>
                {mismatched.length > 50 && <div>외 {mismatched.length - 50}건은 반별 응답 현황 엑셀에 있습니다.</div>}
              </MessageBar>
            )}
          </div>

          <div className={styles.section}>
            <div className={styles.sectionTitle}>
              <span className={styles.badge}>1</span> 반별 응답
            </div>
            <p className={styles.muted} style={{ margin: '0 0 8px' }}>
              담임 폴더에 저장하는 반 파일에는 번호·이름과 답만 들어갑니다. 메일·학번·응답 시간{quiz ? '·점수' : ''}은 넣지 않습니다.
            </p>
            {!quiz && <div className={styles.row} style={{ alignItems: 'center', marginBottom: 8 }}>
              <span className={styles.muted}>대상 학년(응답이 없는 반도 미응답으로 셉니다):</span>
              <div style={{ display: 'flex', gap: 16 }}>
                {GRADES.map((g) => (
                  <Checkbox
                    key={g}
                    label={`${g}학년`}
                    checked={grades.indexOf(g) >= 0}
                    disabled={!!busy}
                    onChange={(_, v) => setGrades(v ? [...grades, g].sort() : grades.filter((x) => x !== g))}
                  />
                ))}
              </div>
            </div>}
            <div className={styles.tableWrap}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>
                      <Checkbox ariaLabel="모든 반" checked={off.length === 0} disabled={!!busy} onChange={(_, v) => toggleAll(!!v)} />
                    </th>
                    <th>반</th>
                    <th>담임</th>
                    <th>응답</th>
                    <th>미응답 학생</th>
                    {Object.keys(sent).length > 0 && <th>결과</th>}
                  </tr>
                </thead>
                <tbody>
                  {list.map((s) => {
                    const k = classKey(s.grade, s.cls);
                    const r = sent[k];
                    const n = s.responses.length;
                    return (
                      <tr key={k} className={r && r.error ? (styles as unknown as Record<string, string>).bad : undefined}>
                        <td>
                          <Checkbox
                            ariaLabel={`${s.grade}학년 ${s.cls}반 보내기`}
                            checked={off.indexOf(k) < 0}
                            disabled={!!busy}
                            onChange={(_, v) => setOff(v ? off.filter((x) => x !== k) : [...off, k])}
                          />
                        </td>
                        <td style={{ whiteSpace: 'nowrap' }}>
                          <b>
                            {s.grade}-{s.cls}
                          </b>
                        </td>
                        <td style={{ whiteSpace: 'nowrap' }}>{s.teacher ? s.teacher.teacherName : <span className={styles.muted}>명단에 없음</span>}</td>
                        <td style={{ whiteSpace: 'nowrap', minWidth: 110 }}>
                          {n}/{s.total} <span className={styles.muted}>({pct(n, s.total)}%)</span>
                          {(s.extra || []).length > 0 && <span className={styles.muted}> + 명단에 없는 답 {s.extra!.length}건</span>}
                          <span className={styles.circBar} style={{ display: 'block' }}>
                            <span style={{ width: `${pct(n, s.total)}%` }} />
                          </span>
                        </td>
                        <td style={{ fontSize: 12.5 }}>
                          {s.missing.length ? missingText(s.missing) : s.check.length || !s.total ? '' : <span className={styles.okText}>모두 응답</span>}
                          {s.check.length > 0 && (
                            <div className={styles.checkText}>
                              확인 필요(이름 다름):
                              {checkLines(s).map((l, i) => (
                                <div key={i} className={styles.checkLine}>
                                  {l}
                                </div>
                              ))}
                            </div>
                          )}
                        </td>
                        {Object.keys(sent).length > 0 && (
                          <td style={{ whiteSpace: 'nowrap', fontSize: 12.5 }}>
                            {r ? (
                              <>
                                {safeUrl(r.fileUrl) && (
                                  <ExternalLink href={safeUrl(r.fileUrl) || ''}>
                                    파일
                                  </ExternalLink>
                                )}
                                {r.chat === 'ok' && ' · 💬 보냄'}
                                {r.chat === 'self' && ' · 내 반'}
                                {r.error && <div style={{ color: 'var(--rs-bad)' }}>{r.error}</div>}
                              </>
                            ) : (
                              <span className={styles.muted}>-</span>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <div className={styles.row} style={{ marginTop: 10 }}>
              <DefaultButton text="반별 응답 현황 엑셀 받기" iconProps={{ iconName: 'ExcelDocument' }} disabled={!!busy} onClick={() => downloadSummary().catch((e: Error) => setError(friendlyError(e)))} />
            </div>
          </div>

          <div className={styles.section}>
            <div className={styles.sectionTitle}>
              <span className={styles.badge}>2</span> 담임 선생님께 보내기
            </div>
            <div className={styles.row}>
              <TextField
                label={quiz ? '활동명(반 폴더·파일 이름)' : '설문 이름(반 폴더·파일 이름)'}
                value={title}
                onChange={(_, v) => setTitle(v || '')}
                disabled={!!busy}
                required
                errorMessage={title.trim() && !safeTitle ? '쓸 수 없는 글자만 있습니다. 글자나 숫자를 넣어 주세요.' : undefined}
                styles={{ root: { minWidth: 280, flex: 1 } }}
              />
            </div>
            <TextField label="덧붙일 말(선택)" multiline autoAdjustHeight value={note} onChange={(_, v) => setNote(v || '')} disabled={!!busy} placeholder="예: 미응답 학생은 금요일까지 응답하도록 안내 부탁드립니다." />
            <Checkbox label="채팅에 미응답 학생 이름 넣기" checked={withMissing} onChange={(_, v) => setWithMissing(!!v)} disabled={!!busy} styles={{ root: { marginTop: 10 } }} />
            <div className={styles.row} style={{ marginTop: 12, alignItems: 'center' }}>
              <PrimaryButton
                text={`${chosen.length}개 반 저장하고 보내기`}
                iconProps={{ iconName: 'Send' }}
                disabled={!!busy || !chosen.length || !safeTitle}
                onClick={() => send().catch((e: Error) => {
                  setBusy(undefined);
                  setError(friendlyError(e));
                })}
              />
              <span className={styles.muted}>담임 선생님께 선생님 이름으로 1:1 채팅이 갑니다.</span>
            </div>
            {log.length > 0 && (
              <div className={styles.log}>
                {log.map((l, i) => (
                  <div key={i} className={(styles as unknown as Record<string, string>)[l.level] || ''}>
                    {l.text}
                  </div>
                ))}
              </div>
            )}
          </div>
        </>
      )}
      {confirmEl}
    </div>
  );
}

function Stat(p: { icon: string; value: string; label: string }): React.ReactElement {
  return (
    <div className={styles.stat}>
      <span className={styles.statIcon}>{p.icon}</span>
      <div>
        <div className={styles.statValue}>{p.value}</div>
        <div className={styles.muted}>{p.label}</div>
      </div>
    </div>
  );
}
