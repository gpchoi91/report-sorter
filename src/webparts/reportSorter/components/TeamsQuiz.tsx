import * as React from 'react';
import { DefaultButton, MessageBar, MessageBarButton, MessageBarType, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { ExternalLink } from './ExternalLink';
import { Graph, friendlyError } from '../services/graph';
import { safeUrl } from '../services/safeUrl';
import { toStudentId } from '../services/classify';
import { IAnswerBook, IQuizCheck, bookFromLink, listAnswerBooks, looksLike } from '../services/teamsQuiz';

const SHOW_FIRST = 6;
const PLACE: { [k in IAnswerBook['place']]: string } = { me: '내 원드라이브', team: '수업 팀 파일', link: '붙여 넣은 주소' };

/** 이 컴퓨터 시간으로 '12월 18일 14:03' */
export function whenText(iso: string | undefined): string {
  const d = new Date(iso || '');
  if (isNaN(d.getTime())) return '';
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getMonth() + 1}월 ${d.getDate()}일 ${p(d.getHours())}:${p(d.getMinutes())}`;
}

/** 퀴즈 답이 모인 엑셀 고르기(내 원드라이브·수업 팀 파일·주소 붙여 넣기) */
export function BookPick(p: { graph: Graph; teamId: string; title: string; disabled?: boolean; onPick: (b: IAnswerBook) => void }): React.ReactElement {
  const { graph, teamId, title } = p;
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
  const shown = all ? books : books.slice(0, SHOW_FIRST);
  return (
    <div>
      <ol style={{ margin: '0 0 12px', paddingLeft: 20, lineHeight: 1.7 }}>
        <li>
          Forms에서 이 퀴즈를 열고 <b>응답</b> 탭 › <b>Excel에서 열기</b>를 누릅니다. 답이 모인 엑셀이 내 원드라이브나 수업 팀 파일에 생깁니다.
        </li>
        <li>아래에서 그 엑셀을 고릅니다. 내려받지 않아도 됩니다.</li>
      </ol>
      {!found && !err && <Spinner size={SpinnerSize.medium} label="엑셀을 찾는 중..." />}
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<MessageBarButton text="다시 찾기" onClick={() => setTurn(turn + 1)} />}>
          {err}
        </MessageBar>
      )}
      {found && found.failed && <MessageBar isMultiline>일부 자리는 잠시 오류로 찾아보지 못했습니다. 찾는 엑셀이 없으면 ‘다시 찾기’를 눌러 주세요.</MessageBar>}
      {found && !books.length && <p className={styles.muted}>아직 엑셀이 없습니다. 위 1번처럼 Forms에서 ‘Excel에서 열기’를 누른 뒤 ‘다시 찾기’를 눌러 주세요.</p>}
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
        {books.length > shown.length && <DefaultButton text={`엑셀 ${books.length - shown.length}개 더 보기`} onClick={() => setAll(true)} />}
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
export function QuizStatus(p: { book: IAnswerBook; check: IQuizCheck; sentCount: number; disabled?: boolean; onReload: () => void }): React.ReactElement {
  const { check, book } = p;
  const url = safeUrl(book.webUrl);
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
      </p>
      {check.behind.length > 0 ? (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>{check.behind.length}명은 팀즈에 냈는데 엑셀에 답이 없습니다</b>: {check.behind.map((s) => `${toStudentId(s)} ${s.name}`).join(', ')}. 엑셀에 새 답이 아직 채워지지 않은 것일 수 있습니다. 아래 ‘엑셀 열기’로 한 번 연 뒤 ‘다시 읽기’를
          눌러 주세요. 지금 보내면 이 학생들은 답도 없고, 안 낸 학생으로도 알리지 않습니다.
        </MessageBar>
      ) : (
        <p className={styles.okText} style={{ margin: '0 0 6px' }}>
          ✅ 팀즈 과제에 낸 학생의 답이 모두 엑셀에 있습니다.
        </p>
      )}
      <div className={styles.row} style={{ alignItems: 'center', marginTop: 8 }}>
        {url && <ExternalLink href={url}>엑셀 열기</ExternalLink>}
        <DefaultButton text="다시 읽기" iconProps={{ iconName: 'Refresh' }} disabled={p.disabled} onClick={p.onReload} />
        <span className={styles.muted}>새 답은 엑셀을 열 때 채워집니다.</span>
      </div>
    </div>
  );
}
