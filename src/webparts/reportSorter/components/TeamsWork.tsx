import * as React from 'react';
import { Checkbox, DefaultButton, Dropdown, IDropdownStyles, MessageBar, MessageBarButton, MessageBarType, PrimaryButton, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { copyText } from './Confirm';
import { CLASS_TEAM_NOTE, IOwnedTeam } from '../services/teamMembers';
import { WORK_NAME, WORK_SCOPES, workAdminRequest } from '../services/teamsWorkPerm';
import {
  IWorkAssignment,
  IWorkChange,
  IWorkRecord,
  IWorkResult,
  countSubmissions,
  fetchWork,
  isWorkPermError,
  listAssignments,
  listWorkTeams,
  workChanges,
  workErrorText,
  workSchoolYear
} from '../services/teamsWork';
import { IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { IHomeroom, IStudent, classKey, toStudentId } from '../services/classify';
import { IPlanItem } from '../services/processor';
import { pool } from '../services/pool';
import { quizAnswersUrl } from '../services/teamsQuiz';
import { IUploadHistory } from '../services/history';

/** 과제 목록에서 '낸 학생 수'를 미리 세어 보일 과제 수(최근 것부터) */
const COUNT_FIRST = 8;
/** 처음에 보일 과제 수(나머지는 '더 보기') */
const SHOW_FIRST = 8;

// Fluent styles는 lineHeight 숫자에 px를 붙인다. 배수는 꼭 글자로(팀 이름이 잘리지 않게)
const dropStyles: Partial<IDropdownStyles> = {
  root: { maxWidth: 560 },
  title: { height: 'auto', minHeight: 32, lineHeight: '1.4', paddingTop: 5, paddingBottom: 5, whiteSpace: 'normal' },
  dropdownItem: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownItemSelected: { height: 'auto', minHeight: 36, paddingTop: 6, paddingBottom: 6 },
  dropdownOptionText: { whiteSpace: 'normal', wordBreak: 'keep-all', overflowWrap: 'anywhere', lineHeight: '1.4' }
};

const DAYS = ['일', '월', '화', '수', '목', '금', '토'];
const two = (n: number): string => (n < 10 ? `0${n}` : String(n));

/** '12월 18일(금) 23:59' (이 컴퓨터 시간대) */
export function dueText(iso: string | undefined): string {
  if (!iso) return '마감 없음';
  const d = new Date(iso);
  if (isNaN(d.getTime())) return '마감 없음';
  return `마감 ${d.getMonth() + 1}월 ${d.getDate()}일(${DAYS[d.getDay()]}) ${two(d.getHours())}:${two(d.getMinutes())}`;
}

const dayText = (iso: string): string => {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? '' : `${d.getMonth() + 1}월 ${d.getDate()}일`;
};

const names = (list: IStudent[]): string => list.map((s) => `${toStudentId(s)} ${s.name}`).join(', ');

/** 오류 막대: 글 + 다시 하기 + (권한 문제면) 관리자에게 보낼 글 복사 */
function WorkError(p: { error: unknown; onRetry: () => void }): React.ReactElement {
  const [copied, setCopied] = React.useState(false);
  const perm = isWorkPermError(p.error);
  return (
    <MessageBar
      messageBarType={MessageBarType.error}
      isMultiline
      actions={
        <div>
          {perm && (
            <MessageBarButton
              text={copied ? '✓ 복사했습니다' : '관리자에게 보낼 글 복사'}
              onClick={async () => {
                if (await copyText(workAdminRequest())) setCopied(true);
              }}
            />
          )}
          <MessageBarButton text="다시 하기" onClick={p.onRetry} />
        </div>
      }
    >
      {workErrorText(p.error)}
    </MessageBar>
  );
}

/** 맨 위 '보고서를 어디서 가져올까요?' */
export function WorkSource(p: { value: 'pc' | 'teams'; disabled?: boolean; onChange: (v: 'pc' | 'teams') => void }): React.ReactElement {
  const item = (v: 'pc' | 'teams', icon: string, title: string, desc: string): React.ReactElement => (
    <button type="button" role="radio" aria-checked={p.value === v} disabled={p.disabled} className={`${styles.workPick} ${p.value === v ? styles.workOn : ''}`} onClick={() => p.value !== v && p.onChange(v)}>
      <span className={styles.workMain}>
        <b>
          {icon} {title}
        </b>
        <span className={styles.muted} style={{ display: 'block' }}>
          {desc}
        </span>
      </span>
    </button>
  );
  return (
    <div className={styles.section}>
      <div className={styles.sectionTitle}>보고서를 어디서 가져올까요?</div>
      <div className={styles.workSrc} role="radiogroup" aria-label="보고서를 가져올 곳">
        {item('pc', '📂', '내 컴퓨터 파일', '리로스쿨 등에서 내려받은 파일 올리기')}
        {item('teams', '📘', WORK_NAME, '수업 팀 과제로 낸 파일이나 퀴즈 답을 바로 보내기')}
      </div>
    </div>
  );
}

/** 학생이 낸 모양: 파일(보고서) / 퀴즈(Forms 답이 모인 엑셀) */
export type WorkKind = 'file' | 'quiz';

export interface IWorkPicked {
  kind: WorkKind;
  team: IOwnedTeam;
  assignment: IWorkAssignment;
  result: IWorkResult;
}

/** 수업 팀과 과제, 보낼 것(낸 파일·퀴즈 답)을 고르고 가져오기 */
export function WorkPick(p: {
  graph: Graph;
  data: IAppData;
  history: IUploadHistory[];
  disabled?: boolean;
  /** 이 기능 단추를 누른 때 바로 받기 시작한 권한(동의 창이 팝업 차단에 걸리지 않게). 없으면 '수업 팀 불러오기' 단추부터 */
  asked?: Promise<void>;
  onPicked: (r: IWorkPicked) => void;
}): React.ReactElement {
  const { graph, data } = p;
  const [ready, setReady] = React.useState<Promise<void> | undefined>(p.asked);
  const [teams, setTeams] = React.useState<IOwnedTeam[] | undefined>();
  const [unknown, setUnknown] = React.useState(0);
  const [team, setTeam] = React.useState<IOwnedTeam | undefined>();
  const [works, setWorks] = React.useState<IWorkAssignment[] | undefined>();
  const [counts, setCounts] = React.useState<{ [id: string]: { done: number; total: number } | null }>({});
  const [work, setWork] = React.useState<IWorkAssignment | undefined>();
  const [kind, setKind] = React.useState<WorkKind>('file');
  /** 선생님이 직접 고른 뒤에는 자동으로 바꾸지 않는다 */
  const kindTouched = React.useRef(false);
  const [all, setAll] = React.useState(false);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<{ e: unknown; retry: () => void } | undefined>();
  /** 고르기를 바꾸거나 화면을 떠나면 앞서 부른 결과는 버린다 */
  const req = React.useRef(0);
  React.useEffect(
    () => () => {
      req.current = -1;
    },
    []
  );

  /** 누른 때 바로 권한부터 받는다(다른 await 전에) */
  const ask = (): void => setReady(graph.askScopes(WORK_SCOPES));

  const pickTeam = (t: IOwnedTeam): void => {
    const my = ++req.current;
    setTeam(t);
    setWorks(undefined);
    setWork(undefined);
    setCounts({});
    setAll(false);
    setErr(undefined);
    setBusy('과제를 불러오는 중...');
    listAssignments(graph, t.id)
      .then((list) => {
        if (my !== req.current) return;
        setWorks(list);
        setBusy(undefined);
        // 낸 학생 수는 뒤에서 천천히(실패하면 비워 둠)
        pool(list.slice(0, COUNT_FIRST), 2, async (a) => {
          if (my !== req.current) return;
          const c = await countSubmissions(graph, t.id, a.id).catch(() => null);
          if (my === req.current) setCounts((prev) => ({ ...prev, [a.id]: c }));
        }).catch(() => undefined);
      })
      .catch((e) => {
        if (my !== req.current) return;
        setBusy(undefined);
        setErr({ e, retry: () => pickTeam(t) });
      });
  };

  React.useEffect(() => {
    if (!ready) return;
    const my = ++req.current;
    setErr(undefined);
    setBusy('내 수업 팀을 불러오는 중...');
    ready
      .then(() => listWorkTeams(graph, data.me.id))
      .then((r) => {
        if (my !== req.current) return;
        setBusy(undefined);
        setTeams(r.teams);
        setUnknown(r.unknown.length);
        if (r.teams.length === 1) pickTeam(r.teams[0]);
      })
      .catch((e) => {
        if (my !== req.current) return;
        setBusy(undefined);
        setErr({ e, retry: ask });
      });
  }, [ready]);

  // 과제에 퀴즈가 붙어 있으면 '퀴즈로 답한 과제'를 미리 골라 둔다(모르면 그대로)
  React.useEffect(() => {
    if (!team || !work) return undefined;
    let on = true;
    kindTouched.current = false;
    quizAnswersUrl(graph, team.id, work.id)
      .then((u) => on && !kindTouched.current && setKind(u ? 'quiz' : 'file'))
      .catch(() => undefined);
    return () => {
      on = false;
    };
  }, [graph, team, work]);

  const fetchNow = (): void => {
    if (!team || !work) return;
    kindTouched.current = true;
    const my = ++req.current;
    setErr(undefined);
    setBusy('낸 학생을 확인하는 중...');
    fetchWork(graph, team.id, work, data.students, workSchoolYear(data))
      .then((result) => {
        if (my !== req.current) return;
        setBusy(undefined);
        p.onPicked({ kind, team, assignment: work, result });
      })
      .catch((e) => {
        if (my !== req.current) return;
        setBusy(undefined);
        setErr({ e, retry: fetchNow });
      });
  };

  const sentAt = (a: IWorkAssignment): string | undefined => {
    const h = p.history.find((x) => x.work && x.work.assignmentId === a.id);
    return h && dayText(h.at);
  };
  const shown = works ? (all ? works : works.slice(0, SHOW_FIRST)) : [];

  return (
    <div className={styles.section}>
      <div className={styles.sectionTitle}>
        <span className={styles.badge}>1</span> 어느 과제인가요?
      </div>
      {!ready && <PrimaryButton text="수업 팀 불러오기" iconProps={{ iconName: 'Download' }} onClick={ask} />}
      {err && <WorkError error={err.e} onRetry={err.retry} />}
      {teams && teams.length > 0 && (
        <>
          <Dropdown
            label="수업 팀"
            placeholder="팀을 고르세요"
            options={teams.map((t) => ({ key: t.id, text: t.displayName }))}
            selectedKey={team ? team.id : null}
            disabled={p.disabled}
            styles={dropStyles}
            onChange={(_, o) => {
              const t = o && teams.find((x) => x.id === o.key);
              if (t && (!team || t.id !== team.id)) pickTeam(t);
            }}
          />
          <p className={styles.muted}>내가 교사(소유자)로 있는 수업 팀만 보입니다.{unknown > 0 ? ` 잠시 오류로 확인하지 못한 팀이 ${unknown}개 있습니다. 찾는 팀이 없으면 이 화면을 다시 열어 주세요.` : ''}</p>
        </>
      )}
      {teams && !teams.length && !err && (
        <MessageBar isMultiline>
          교사(소유자)로 있는 수업 팀이 없습니다. {CLASS_TEAM_NOTE.replace('넣을 수 있어요', '넣을 수 있습니다')} 팀즈에서 수업 팀을 만들고 과제를 낸 뒤 다시 열어 주세요.
          {unknown > 0 ? ` (잠시 오류로 확인하지 못한 팀 ${unknown}개)` : ''}
        </MessageBar>
      )}
      {works && (
        <>
          <div style={{ fontWeight: 600, marginTop: 8 }}>과제</div>
          {!works.length && <p className={styles.muted}>이 팀에는 학생에게 나간 과제가 없습니다.</p>}
          <div className={styles.workList} role="radiogroup" aria-label="과제">
            {shown.map((a) => {
              const on = !!work && work.id === a.id;
              const c = counts[a.id];
              const sent = sentAt(a);
              return (
                <button key={a.id} type="button" role="radio" aria-checked={on} disabled={p.disabled} className={`${styles.workPick} ${on ? styles.workOn : ''}`} onClick={() => setWork(a)}>
                  <span className={styles.workDot} />
                  <span className={styles.workMain}>
                    <b>{a.title}</b> {sent && <span className={styles.tag}>{sent} 보냄</span>}
                    {a.due && Date.parse(a.due) > Date.now() && <span className={styles.tag}>아직 마감 전</span>}
                    <span className={styles.muted} style={{ display: 'block' }}>
                      {dueText(a.due)}
                    </span>
                  </span>
                  {c && (
                    <span className={styles.workRight}>
                      <b>
                        {c.done} / {c.total}명
                      </b>
                      <span className={styles.muted} style={{ display: 'block' }}>
                        낸 학생
                      </span>
                    </span>
                  )}
                </button>
              );
            })}
          </div>
          {works.length > shown.length && <DefaultButton text={`지난 과제 ${works.length - shown.length}개 더 보기`} onClick={() => setAll(true)} styles={{ root: { marginBottom: 12 } }} />}
          {works.length > 0 && (
            <>
              <div style={{ fontWeight: 600, margin: '4px 0 6px' }}>학생이 무엇으로 냈나요?</div>
              <div className={styles.workSrc} role="radiogroup" aria-label="학생이 낸 것" style={{ marginBottom: 12 }}>
                {(
                  [
                    ['file', '📎 파일로 낸 과제', '한글·워드·PDF처럼 학생이 붙여 낸 파일을 보냅니다'],
                    ['quiz', '📊 퀴즈로 답한 과제', 'Forms 퀴즈 답이 모인 엑셀을 골라 반별로 나눠 보냅니다']
                  ] as [WorkKind, string, string][]
                ).map(([k, name, desc]) => (
                  <button key={k} type="button" role="radio" aria-checked={kind === k} disabled={p.disabled} className={`${styles.workPick} ${kind === k ? styles.workOn : ''}`} onClick={() => { kindTouched.current = true; setKind(k); }}>
                    <span className={styles.workDot} />
                    <span className={styles.workMain}>
                      <b>{name}</b>
                      <span className={styles.muted} style={{ display: 'block' }}>
                        {desc}
                      </span>
                    </span>
                  </button>
                ))}
              </div>
            <div className={styles.row} style={{ alignItems: 'center' }}>
              <PrimaryButton text={kind === 'quiz' ? '답이 모인 엑셀 고르기' : '낸 보고서 가져오기'} iconProps={{ iconName: kind === 'quiz' ? 'ExcelDocument' : 'Download' }} disabled={!work || !!busy || p.disabled} onClick={fetchNow} />
              <span className={styles.muted}>아직 담임 선생님께 보내지 않습니다. 먼저 확인합니다.</span>
            </div>
            </>
          )}
        </>
      )}
      {busy && <Spinner size={SpinnerSize.medium} label={busy} style={{ marginTop: 10 }} />}
    </div>
  );
}

/** 가져온 보고서 확인: 낸·안 낸·늦게 낸 학생 수와 반별 표 */
export function WorkSummary(p: {
  picked: IWorkPicked;
  items: IPlanItem[];
  missing: string[];
  roster: IStudent[];
  homerooms: IHomeroom[];
  tellMissing: boolean;
  disabled?: boolean;
  onTellMissing: (on: boolean) => void;
  /** 반을 눌렀을 때 그 반의 파일 카드 */
  renderClass: (key: string) => React.ReactNode;
}): React.ReactElement {
  const { result } = p.picked;
  const [open, setOpen] = React.useState<string | undefined>();
  const byId = new Map<string, IStudent>();
  p.roster.forEach((s) => byId.set(toStudentId(s), s));
  const rows = new Map<string, { grade: number; cls: number; done: Set<string>; files: number; miss: string[] }>();
  const row = (g: number, c: number): { grade: number; cls: number; done: Set<string>; files: number; miss: string[] } => {
    const k = classKey(g, c);
    const r = rows.get(k) || { grade: g, cls: c, done: new Set<string>(), files: 0, miss: [] };
    rows.set(k, r);
    return r;
  };
  Object.keys(result.sent).forEach((id) => {
    const s = byId.get(id);
    if (s) row(s.grade, s.cls).done.add(id);
  });
  p.items.forEach((i) => i.grade && i.cls && row(i.grade, i.cls).files++);
  p.missing.forEach((id) => {
    const s = byId.get(id);
    if (s) row(s.grade, s.cls).miss.push(s.name);
  });
  const list = Array.from(rows.entries()).sort((a, b) => a[1].grade - b[1].grade || a[1].cls - b[1].cls);
  const done = Object.keys(result.sent).length;
  const strays = p.items.filter((i) => !i.grade || !i.cls);
  return (
    <>
      <div className={styles.workNums}>
        <div className={`${styles.workNum} ${styles.workNumOk}`}>
          <b>{done}명</b>
          <span>낸 학생 (파일 {p.items.length}개)</span>
        </div>
        <div className={`${styles.workNum} ${styles.workNumMiss}`}>
          <b>{p.missing.length}명</b>
          <span>안 낸 학생</span>
        </div>
        <div className={styles.workNum}>
          <b>{result.late.length}명</b>
          <span>늦게 낸 학생</span>
        </div>
      </div>
      <div className={styles.tableWrap}>
        <table className={styles.table}>
          <thead>
            <tr>
              <th>반</th>
              <th>담임</th>
              <th>낸 학생</th>
              <th>파일</th>
              <th>안 낸 학생</th>
            </tr>
          </thead>
          <tbody>
            {list.map(([k, r]) => {
              const hr = p.homerooms.find((h) => h.grade === r.grade && h.cls === r.cls);
              return (
                <React.Fragment key={k}>
                  <tr>
                    <td>
                      <button type="button" className={styles.workRowBtn} aria-expanded={open === k} disabled={!r.files} onClick={() => setOpen(open === k ? undefined : k)}>
                        {r.files ? (open === k ? '▾ ' : '▸ ') : ''}
                        {r.grade}학년 {r.cls}반
                      </button>
                    </td>
                    <td>{hr ? hr.teacherName : <span className={styles.badText}>담임 없음</span>}</td>
                    <td>{r.done.size}명</td>
                    <td>{r.files}개</td>
                    <td>{r.miss.length ? `${r.miss.length}명 · ${r.miss.join(', ')}` : <span className={styles.muted}>모두 냄</span>}</td>
                  </tr>
                  {open === k && (
                    <tr>
                      <td colSpan={5}>{p.renderClass(k)}</td>
                    </tr>
                  )}
                </React.Fragment>
              );
            })}
          </tbody>
        </table>
      </div>
      {!done && !p.items.length && <MessageBar>아직 보고서를 낸 학생이 없습니다.</MessageBar>}
      <p className={styles.muted}>반을 누르면 학생과 파일을 하나씩 보고 뺄 수 있습니다. 원본은 팀즈 과제에 그대로 남습니다.</p>
      {result.noFile.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>{result.noFile.length}명은 파일 없이 냈습니다</b>(링크만 붙였거나 붙인 것이 없음): {names(result.noFile)}. 복사할 파일이 없으니 팀즈 과제에서 확인해 주세요. 안 낸 학생으로 세지는 않습니다. 퀴즈로 낸 과제라면 ‘다른 과제 고르기’에서 ‘퀴즈로 답한 과제’를 골라 주세요.
        </MessageBar>
      )}
      {result.extraLink.length > 0 && (
        <MessageBar isMultiline>
          파일과 함께 링크도 붙인 학생: {names(result.extraLink)}. 링크는 가져오지 않으니 필요하면 팀즈 과제에서 확인해 주세요.
        </MessageBar>
      )}
      {result.redo.length > 0 && (
        <MessageBar isMultiline>
          다시 내라고 돌려준 학생: {names(result.redo)}. 새로 내면 ‘내가 올린 기록’의 ‘새로 낸 것 확인’으로 보낼 수 있습니다.
        </MessageBar>
      )}
      {result.unknown.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>학생 명단에 없는 구성원 {result.unknown.length}명</b>: {result.unknown.map((u) => `${u.name}(${u.files ? `파일 ${u.files}개` : u.state === 'in' ? '파일 없이 냄' : '안 냄'})`).join(', ')}. 전출했거나 학생 명단의 MS 계정이 다를 수
          있습니다. {strays.length > 0 ? '낸 파일은 아래 ‘반 미지정’에 있으니 보낼 반을 골라 주세요. 고르지 않으면 보내지 않습니다.' : '낸 학생과 안 낸 학생 수에는 넣지 않았습니다.'}
        </MessageBar>
      )}
      {strays.length > 0 && p.renderClass('-')}
      {p.missing.length > 0 && (
        <div style={{ marginTop: 12 }}>
          <Checkbox label={`안 낸 학생 ${p.missing.length}명도 담임 선생님께 함께 알리기`} checked={p.tellMissing} disabled={p.disabled} onChange={(_, c) => p.onTellMissing(!!c)} />
          <p className={styles.muted} style={{ margin: '4px 0 0 28px' }}>
            참여기록에 「미제출(활동 참여)」로 남습니다. 원하는 학생만 낸 활동이라면 체크를 빼 주세요.
          </p>
        </div>
      )}
    </>
  );
}

/** 내가 올린 기록 › 팀즈 과제로 보낸 활동: 그 뒤 새로 내거나 고쳐 낸 학생만 보내기 */
export function WorkMore(p: {
  graph: Graph;
  data: IAppData;
  rec: IWorkRecord;
  /** 고른 학생만 저장하고 담임께 알린다. 잘 보낸 학생의 변경을 돌려준다 */
  onSend: (list: IWorkChange[], onStatus: (s: string) => void) => Promise<{ sent: IWorkChange[]; errors: string[] }>;
}): React.ReactElement {
  const [list, setList] = React.useState<IWorkChange[] | undefined>();
  const [off, setOff] = React.useState<Set<string>>(new Set());
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<unknown>();
  const [done, setDone] = React.useState<{ n: number; errors: string[] } | undefined>();
  const alive = React.useRef(true);
  React.useEffect(
    () => () => {
      alive.current = false;
    },
    []
  );
  // 보내는 동안 창을 닫으려 하면 한 번 묻는다
  React.useEffect(() => {
    if (!busy) return undefined;
    const warn = (e: BeforeUnloadEvent): string => {
      e.preventDefault();
      e.returnValue = '';
      return '';
    };
    window.addEventListener('beforeunload', warn);
    return () => window.removeEventListener('beforeunload', warn);
  }, [busy]);

  const check = (): void => {
    // 누른 때 바로 권한부터(동의 창이 팝업 차단에 걸리지 않게)
    const asked = p.graph.askScopes(WORK_SCOPES);
    setErr(undefined);
    setDone(undefined);
    setList(undefined);
    setOff(new Set());
    setBusy('새로 낸 것을 확인하는 중...');
    asked
      .then(() => fetchWork(p.graph, p.rec.classId, { id: p.rec.assignmentId, title: p.rec.title, due: p.rec.due }, p.data.students, workSchoolYear(p.data)))
      .then((now) => {
        if (!alive.current) return;
        setList(workChanges(p.rec, now));
        setBusy(undefined);
      })
      .catch((e) => {
        if (!alive.current) return;
        setErr(e);
        setBusy(undefined);
      });
  };

  const chosen = (list || []).filter((c) => !off.has(toStudentId(c.student)));
  const teachers = new Set(chosen.map((c) => classKey(c.student.grade, c.student.cls))).size;
  const send = async (): Promise<void> => {
    setErr(undefined);
    setBusy('보내는 중...');
    try {
      const r = await p.onSend(chosen, (s) => alive.current && setBusy(s));
      if (!alive.current) return;
      const ok = new Set(r.sent.map((c) => toStudentId(c.student)));
      setDone({ n: r.sent.length, errors: r.errors });
      setList((prev) => (prev || []).filter((c) => !ok.has(toStudentId(c.student))));
    } catch (e) {
      if (alive.current) setErr(e);
    } finally {
      if (alive.current) setBusy(undefined);
    }
  };
  const news = (list || []).filter((c) => c.kind === 'new').length;
  const again = (list || []).length - news;
  const more = p.rec.more || [];

  return (
    <div style={{ margin: '10px 0' }}>
      <div className={styles.row} style={{ alignItems: 'center' }}>
        <DefaultButton text="새로 낸 것 확인" iconProps={{ iconName: 'Refresh' }} disabled={!!busy} onClick={check} />
        <span className={styles.muted}>
          📘 팀즈 과제 · {p.rec.team} › {p.rec.title}
          {more.map((m) => ` · ${dayText(m.at)}에 ${m.n}명 더 보냄`).join('')}
        </span>
      </div>
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', marginTop: 8 } }} />}
      {err !== undefined && <WorkError error={err} onRetry={check} />}
      {done && (
        <MessageBar messageBarType={done.errors.length ? MessageBarType.warning : MessageBarType.success} isMultiline>
          {done.n}명의 보고서를 보냈습니다.
          {done.errors.map((x) => (
            <div key={x}>• {x}</div>
          ))}
        </MessageBar>
      )}
      {list && !list.length && !done && <MessageBar messageBarType={MessageBarType.success}>그 뒤로 새로 내거나 고쳐 낸 학생이 없습니다.</MessageBar>}
      {list && list.length > 0 && (
        <>
          <p>
            <b>
              {[news ? `새로 낸 학생 ${news}명` : '', again ? `고쳐서 다시 낸 학생 ${again}명` : ''].filter((x) => x).join(', ')}
            </b>
            을 찾았습니다.
          </p>
          <div className={styles.workList}>
            {list.map((c) => {
              const id = toStudentId(c.student);
              return (
                <Checkbox
                  key={id}
                  label={`${id} ${c.student.name} · ${c.kind === 'new' ? '새로 냄' : '다시 냄(새 파일로 바꿈)'} · ${dayText(c.at)} · 파일 ${c.items.length}개`}
                  checked={!off.has(id)}
                  disabled={!!busy}
                  onChange={(_, on) =>
                    setOff((prev) => {
                      const next = new Set(prev);
                      if (on) next.delete(id);
                      else next.add(id);
                      return next;
                    })
                  }
                />
              );
            })}
          </div>
          <PrimaryButton text={`이 ${chosen.length}명만 담임 ${teachers}명께 보내기`} iconProps={{ iconName: 'CloudUpload' }} disabled={!!busy || !chosen.length} onClick={send} />
          <p className={styles.muted}>‘미제출’로 남았던 학생은 ‘제출’로 바뀝니다.{again ? ' 고쳐 내기 전 파일은 백업 폴더로 옮깁니다.' : ''} 바뀐 것이 없는 반에는 채팅이 가지 않습니다.</p>
        </>
      )}
    </div>
  );
}
