import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarButton, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { ExternalLink } from './ExternalLink';
import { Graph, friendlyError } from '../services/graph';
import { safeUrl } from '../services/safeUrl';
import { IHomeroom, classKey, toStudentId } from '../services/classify';
import { IResponse } from '../services/survey';
import { FORMS_HOME, IAnswerBook, IQuizCheck, bookFromLink, listAnswerBooks, looksLike, quizAnswersUrl } from '../services/teamsQuiz';

const SHOW_FIRST = 6;
const PLACE: { [k in IAnswerBook['place']]: string } = { me: '내 원드라이브', team: '수업 팀 파일', link: '붙여 넣은 주소' };

/** 이 컴퓨터 시간으로 '12월 18일 14:03' */
export function whenText(iso: string | undefined): string {
  const d = new Date(iso || '');
  if (isNaN(d.getTime())) return '';
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getMonth() + 1}월 ${d.getDate()}일 ${p(d.getHours())}:${p(d.getMinutes())}`;
}

/** 내려받은 엑셀을 끌어 놓거나 눌러서 고르는 칸 */
function FileDrop(p: { disabled?: boolean; onFile: (f: File) => void }): React.ReactElement {
  const input = React.useRef<HTMLInputElement>(null);
  const [over, setOver] = React.useState(false);
  const press = (): void => {
    if (!p.disabled && input.current) input.current.click();
  };
  const take = (f: File | null | undefined): void => {
    if (f && !p.disabled) p.onFile(f);
  };
  return (
    <>
      <div
        className={`${styles.drop} ${over ? styles.active : ''}`}
        role="button"
        tabIndex={0}
        onClick={press}
        onKeyDown={(e) => {
          if (e.key !== 'Enter' && e.key !== ' ') return;
          e.preventDefault();
          press();
        }}
        onDragOver={(e) => {
          e.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={(e) => {
          e.preventDefault();
          setOver(false);
          take(e.dataTransfer.files[0]);
        }}
      >
        <div className={styles.dropIcon}>{over ? '📥' : '📊'}</div>
        <div>
          <b>내려받은 퀴즈 엑셀을 여기로 끌어 놓으세요</b>
        </div>
        <div className={styles.muted}>또는 눌러서 파일 고르기 · .xlsx</div>
      </div>
      <input
        ref={input}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          take(f);
        }}
      />
    </>
  );
}

/** 퀴즈 답이 모인 엑셀 고르기(내려받은 파일·내 원드라이브·수업 팀 파일·주소 붙여 넣기) */
export function BookPick(p: { graph: Graph; teamId: string; assignmentId: string; title: string; disabled?: boolean; onPick: (b: IAnswerBook) => void; onFile: (f: File) => void }): React.ReactElement {
  const { graph, teamId, assignmentId, title } = p;
  /** 이 퀴즈의 응답 화면(선생님용). 모르면 Forms 첫 화면으로 연다 */
  const [answers, setAnswers] = React.useState<string | undefined>();
  React.useEffect(() => {
    let on = true;
    setAnswers(undefined);
    quizAnswersUrl(graph, teamId, assignmentId)
      .then((u) => on && setAnswers(u))
      .catch(() => undefined);
    return () => {
      on = false;
    };
  }, [graph, teamId, assignmentId]);
  const [found, setFound] = React.useState<{ books: IAnswerBook[]; failed: boolean } | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [all, setAll] = React.useState(false);
  const [link, setLink] = React.useState('');
  const [linkErr, setLinkErr] = React.useState<string | undefined>();
  const [linking, setLinking] = React.useState(false);
  const [turn, setTurn] = React.useState(0);
  const alive = React.useRef(true);
  React.useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);

  React.useEffect(() => {
    let on = true;
    setFound(undefined);
    setErr(undefined);
    setAll(false);
    listAnswerBooks(graph, teamId, title)
      .then((r) => on && setFound(r))
      .catch((e) => on && setErr(friendlyError(e)));
    return () => {
      on = false;
    };
  }, [graph, teamId, title, turn]);

  const byLink = (): void => {
    setLinkErr(undefined);
    setLinking(true);
    bookFromLink(graph, link)
      .then((b) => {
        if (!alive.current) return;
        setLinking(false);
        p.onPick(b);
      })
      .catch((e) => {
        if (!alive.current) return;
        setLinking(false);
        setLinkErr(friendlyError(e));
      });
  };

  const books = found ? found.books : [];
  // 이 퀴즈와 이름이 닮은 엑셀만 먼저 보이고, 상관없어 보이는 것은 눌러야 나온다
  const near = books.filter((b) => looksLike(b.name, title));
  const shown = all ? books : near.slice(0, SHOW_FIRST);
  return (
    <div>
      <ol style={{ margin: '0 0 12px', paddingLeft: 20, lineHeight: 1.7 }}>
        <li>
          {answers ? (
            <>
              <ExternalLink href={answers}>Forms에서 이 퀴즈의 응답 열기 ↗</ExternalLink>를 누르고, 열린 화면에서 <b>Excel에서 열기</b>를 누릅니다.
            </>
          ) : (
            <>
              <ExternalLink href={FORMS_HOME}>Forms 열기 ↗</ExternalLink>를 눌러 이 퀴즈를 고르고 <b>응답 보기</b> › <b>Excel에서 열기</b>를 누릅니다.
            </>
          )}
        </li>
        <li>엑셀이 컴퓨터로 내려받아지면 아래 칸에 끌어 놓습니다. 원드라이브나 수업 팀 파일에 생겼으면 그 아래 목록에서 고릅니다.</li>
      </ol>
      <FileDrop disabled={p.disabled} onFile={p.onFile} />
      {!found && !err && <Spinner size={SpinnerSize.medium} label="엑셀을 찾는 중..." />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<MessageBarButton text="다시 찾기" onClick={() => setTurn(turn + 1)} />}>
          {err}
        </MessageBar>
      )}
      {found && found.failed && <MessageBar isMultiline>일부 자리는 잠시 오류로 찾아보지 못했습니다. 찾는 엑셀이 없으면 ‘다시 찾기’를 눌러 주세요.</MessageBar>}
      {found && !near.length && <p className={styles.muted}>원드라이브와 수업 팀 파일에는 이 퀴즈와 이름이 비슷한 엑셀이 없습니다. 내려받은 엑셀을 위 칸에 놓아 주세요.</p>}
      {shown.length > 0 && (
        <div className={styles.workList}>
          {shown.map((b) => (
            <button key={`${b.driveId}/${b.id}`} type="button" disabled={p.disabled} className={styles.workPick} onClick={() => p.onPick(b)}>
              <span className={styles.workMain}>
                <b>📊 {b.name}</b> {looksLike(b.name, title) && <span className={styles.tag}>과제 이름과 비슷함</span>}
                <span className={styles.muted} style={{ display: 'block' }}>
                  {PLACE[b.place]}
                  {b.modified ? ` · ${whenText(b.modified)}에 고침` : ''}
                </span>
              </span>
            </button>
          ))}
        </div>
      )}
      <div className={styles.row} style={{ alignItems: 'center' }}>
        {books.length > shown.length && <DefaultButton text={`이름이 다른 엑셀까지 ${books.length - shown.length}개 더 보기`} onClick={() => setAll(true)} />}
        {found && <DefaultButton text="다시 찾기" iconProps={{ iconName: 'Refresh' }} disabled={p.disabled} onClick={() => setTurn(turn + 1)} />}
      </div>
      <details style={{ marginTop: 12 }}>
        <summary className={styles.muted}>찾는 엑셀이 목록에 없나요? 주소로 고르기</summary>
        <div className={styles.row} style={{ alignItems: 'flex-end', marginTop: 8 }}>
          <TextField
            label="엑셀 주소"
            placeholder="웹에서 연 엑셀의 주소창 주소"
            value={link}
            onChange={(_, v) => setLink(v || '')}
            styles={{ root: { minWidth: 220, flex: 1 } }}
          />
          <DefaultButton text={linking ? '찾는 중...' : '이 주소로 고르기'} disabled={!link.trim() || linking || p.disabled} onClick={byLink} />
        </div>
        {linkErr && <p className={styles.badText}>{linkErr}</p>}
      </details>
    </div>
  );
}

/** 고른 엑셀이 다 채워졌는지: 답 수·마지막 답 시각, 팀즈에는 냈는데 엑셀에 없는 학생 */
export function QuizStatus(p: {
  /** 원드라이브·팀 파일에서 고른 엑셀. 없으면 내려받은 파일을 올린 것(다시 읽을 수 없어 새로 받아야 함) */
  book?: IAnswerBook;
  check: IQuizCheck;
  sentCount: number;
  /** 과제에 냈지만 학생 명단에 없는 구성원 수 */
  strangers: number;
  disabled?: boolean;
  onReload: () => void;
}): React.ReactElement {
  const { check, book } = p;
  const url = book && safeUrl(book.webUrl);
  return (
    <div style={{ marginTop: 12 }}>
      <p style={{ margin: '0 0 6px' }}>
        엑셀에 모인 답 <b>{check.rows}건</b>
        {check.last && (
          <>
            {' '}
            · 마지막 답 <b>{check.last}</b>
          </>
        )}{' '}
        · 팀즈 과제에 낸 학생 <b>{p.sentCount}명</b>
        {p.strangers > 0 && <> · 냈지만 학생 명단에 없는 구성원 <b>{p.strangers}명</b></>}
      </p>
      {check.behind.length > 0 ? (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>{check.behind.length}명은 팀즈에 냈는데 엑셀에 답이 없습니다</b>: {check.behind.map((s) => `${toStudentId(s)} ${s.name}`).join(', ')}. {book ? '엑셀에 새 답이 아직 채워지지 않은 것일 수 있습니다. 아래 ‘엑셀 열기’로 한 번 연 뒤 ‘다시 읽기’를 눌러 주세요.' : '엑셀을 받은 뒤에 냈을 수 있습니다. Forms에서 엑셀을 다시 받아 올려 주세요.'} 지금 보내면 이 학생들은 답도 없고, 안 낸 학생으로도 알리지 않습니다.
        </MessageBar>
      ) : p.sentCount > 0 ? (
        <p className={styles.okText} style={{ margin: '0 0 6px' }}>
          ✅ 팀즈 과제에 낸 학생의 답이 모두 엑셀에 있습니다.
        </p>
      ) : null}
      <div className={styles.row} style={{ alignItems: 'center', marginTop: 8 }}>
        {url && <ExternalLink href={url}>엑셀 열기</ExternalLink>}
        {book && <DefaultButton text="다시 읽기" iconProps={{ iconName: 'Refresh' }} disabled={p.disabled} onClick={p.onReload} />}
        <span className={styles.muted}>{book ? '새 답은 엑셀을 열 때 채워집니다.' : '이 엑셀을 받은 뒤에 낸 답은 들어 있지 않습니다. 더 냈으면 Forms에서 다시 받아 올려 주세요.'}</span>
      </div>
    </div>
  );
}

/** 학생 명단에서 찾지 못한 답을 보낼 반 고르기. 고르지 않은 답은 보내지 않는다 */
export function UnknownPick(p: { rows: IResponse[]; homerooms: IHomeroom[]; placed: { [line: number]: string }; disabled?: boolean; onChange: (line: number, key: string) => void }): React.ReactElement {
  const options = [{ key: '', text: '보내지 않음' }].concat(
    p.homerooms
      .slice()
      .sort((a, b) => a.grade - b.grade || a.cls - b.cls)
      .map((h) => ({ key: classKey(h.grade, h.cls), text: `${h.grade}학년 ${h.cls}반 (${h.teacherName})` }))
  );
  return (
    <div style={{ marginTop: 12 }}>
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        <b>학생 명단에 없는 답 {p.rows.length}건</b>: 전출했거나 학생 명단의 MS 계정이 다를 수 있습니다. 함께 보내려면 반을 골라 주세요. 고르지 않으면 보내지 않습니다.
      </MessageBar>
      {p.rows.map((r) => (
        <div key={r.line} className={styles.row} style={{ alignItems: 'center', marginTop: 8 }}>
          <span style={{ flex: 1, minWidth: 160 }}>{r.who}</span>
          <Dropdown
            ariaLabel={`${r.who} 답을 보낼 반`}
            options={options}
            selectedKey={p.placed[r.line] || ''}
            disabled={p.disabled}
            styles={{ root: { width: 220 } }}
            onChange={(_, o) => o && p.onChange(r.line, String(o.key))}
          />
        </div>
      ))}
    </div>
  );
}
