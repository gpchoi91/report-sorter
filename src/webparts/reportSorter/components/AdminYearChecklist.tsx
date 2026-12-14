import * as React from 'react';
import { Checkbox, DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { APP_ROOT_FOLDER, DATA_FOLDER, IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { readText, writeJson, IStoreLocation } from '../services/store';
import { audit } from '../services/audit';
import { shortName } from '../services/classify';
import { shortStamp } from '../services/dates';
import { saveBlob } from '../services/download';
import { isTestEnv } from '../services/env';
import { APP_VERSION, REQUIRED_SCOPES } from '../services/version';
import { roleRows } from '../services/roles';
import { Segment } from './LookupView';
import { useConfirm } from './Confirm';
import {
  CHECKLIST_BROKEN,
  CHECKLIST_FILE,
  EXTRA_SCOPES,
  IChecklistFile,
  IStepRecord,
  IYearStep,
  NOTE_MAX,
  StepState,
  YEAR_GROUPS,
  changedThisPrep,
  defaultChecklistYear,
  goReady,
  parseChecklistText,
  progress,
  roleCheckId,
  sameRecord,
  withRecord,
  yearRecords
} from '../services/yearChecklist';
import { IHandoverRole, buildHandoverDocx, handoverFileName, orderedSteps, roleStatus } from '../services/handoverDoc';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appName: string;
  appLink?: string;
  /** 지금 관리 화면에 있는 탭 key */
  tabs: string[];
  /** 지금 '새 학년도·학생 자료' 안에 있는 갈래 key */
  parts: string[];
  onGo: (tab: string, part?: string) => void;
  /** 다른 기능 열 수 있나·열기 */
  canOpen?: (feature: string) => boolean;
  onOpenFeature?: (feature: string) => void;
}

function stamp(iso: string): string {
  const d = new Date(iso);
  return isNaN(d.getTime()) ? '' : shortStamp(d);
}

/** 담당자 표와 문서에 쓰는 역할 줄(역할별 확인 기록 포함) */
export function handoverRoles(config: IAppConfig, data: Pick<IAppData, 'settings'>, year: number, recs: { [id: string]: IStepRecord }): IHandoverRole[] {
  return roleRows(config, data).map((r) => {
    const c = data.settings.changes && data.settings.changes[r.key];
    const ok = recs[roleCheckId(r.key)];
    return {
      key: r.key,
      role: r.role,
      people: r.list.map((p) => p.name || p.email || '(이름 없음)'),
      changedBy: c && c.by,
      changedAt: c && c.at,
      changedThisPrep: changedThisPrep(c && c.at, year),
      confirmedBy: ok && ok.state === 'done' ? ok.by : undefined,
      confirmedAt: ok && ok.state === 'done' ? ok.at : undefined
    };
  });
}

async function readChecklist(graph: Graph, loc: IStoreLocation): Promise<{ file: IChecklistFile; broken: boolean; raw?: string }> {
  const raw = await readText(graph, loc, CHECKLIST_FILE);
  const r = parseChecklistText(raw);
  return { ...r, raw: r.broken ? raw : undefined };
}

/** 관리 › 새 학년도 체크리스트(1.77.0): 학년도별로 누가·언제 했는지 남기고, 인수인계 Word 문서를 같은 목록으로 만든다 */
export function AdminYearChecklist(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const base = defaultChecklistYear();
  const test = isTestEnv();
  const [year, setYear] = React.useState(base);
  const [file, setFile] = React.useState<IChecklistFile | undefined>();
  const [broken, setBroken] = React.useState(false);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [noteEdit, setNoteEdit] = React.useState<{ id: string; text: string } | undefined>();
  const [docBusy, setDocBusy] = React.useState(false);
  const [open, setOpen] = React.useState<{ [id: string]: boolean }>({});
  const [confirm, confirmEl] = useConfirm();
  const seq = React.useRef(0);
  /** 확인창을 기다리는 동안에도 두 번 누르지 않게 */
  const lock = React.useRef(false);

  const load = React.useCallback(async (): Promise<void> => {
    const my = ++seq.current;
    setLoadErr(undefined);
    try {
      const r = await readChecklist(graph, data.settingsLoc);
      if (my !== seq.current) return;
      setFile(r.file);
      setBroken(r.broken);
    } catch (e) {
      if (my === seq.current) setLoadErr(friendlyError(e));
    }
  }, [graph, data.settingsLoc]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  const steps = orderedSteps();
  const recs = file ? yearRecords(file, year) : {};
  const pg = progress(recs, steps);
  const finished = pg.done + pg.skip;
  const left = pg.total - finished;
  const me = { by: shortName(data.me.displayName), email: (data.me.mail || data.me.userPrincipalName || '').toLowerCase() };
  const roles = handoverRoles(config, data, year, recs);
  const rolesLeft = roles.filter((r) => !roleStatus(r).ok).length;
  const next = steps.find((s) => !recs[s.id]);
  const off = !file || !!loadErr || !!busy || docBusy;

  /**
   * 저장 직전에 다시 읽어 그 항목만 바꾼다. 화면에서 본 기록과 지금 파일이 다르면(다른 관리자가 그사이 바꿈) 저장하지 않고 새로 보여 준다.
   * 쓴 뒤 다시 읽어 내 기록이 들어갔는지 확인하고, 아니면 한 번 더 쓴다.
   */
  const save = async (id: string, seen: IStepRecord | undefined, rec: IStepRecord | undefined, what: string): Promise<boolean> => {
    setBusy(id);
    setMsg(undefined);
    seq.current++; // 읽는 중이던 결과가 나중에 덮지 않게
    try {
      for (let attempt = 0; attempt < 2; attempt++) {
        const cur = await readChecklist(graph, data.settingsLoc);
        if (attempt === 0 && !sameRecord(yearRecords(cur.file, year)[id], seen)) {
          setFile(cur.file);
          setMsg({ ok: false, text: '다른 관리자가 방금 이 항목을 바꿨습니다. 새로 읽은 내용을 확인한 뒤 다시 눌러 주세요.' });
          return false;
        }
        // 깨진 파일은 덮어쓰기 전에 원본을 남긴다
        if (cur.broken && cur.raw !== undefined) await writeJson(graph, data.settingsLoc, CHECKLIST_BROKEN, { raw: cur.raw, savedAt: new Date().toISOString() });
        const nextFile = withRecord(cur.file, year, id, rec);
        await writeJson(graph, data.settingsLoc, CHECKLIST_FILE, nextFile);
        const check = await readChecklist(graph, data.settingsLoc);
        if (sameRecord(yearRecords(check.file, year)[id], rec)) {
          setFile(check.file);
          setBroken(check.broken);
          audit('admin', `새 학년도 체크리스트 ${what}`, 1, `${year} ${id}`);
          return true;
        }
      }
      throw new Error('저장한 뒤 다시 읽었는데 기록이 보이지 않습니다(다른 관리자와 동시에 저장했을 수 있습니다).');
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)} 잠시 뒤 다시 눌러 주세요.` });
      load().catch(() => undefined);
      return false;
    } finally {
      setBusy(undefined);
    }
  };

  const guarded = async (fn: () => Promise<void>): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    // 확인창을 기다리는 동안에도 학년도·다른 단추를 막는다(옛 학년도 기록을 바꾸지 않게)
    setBusy('ask');
    try {
      await fn();
    } finally {
      // 이 잠금은 이 함수만 켜고 끄므로 경쟁이 없다
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
    }
  };

  const setState = (id: string, title: string, state: StepState | undefined): Promise<void> =>
    guarded(async () => {
      const cur = recs[id];
      if (!state && cur) {
        const other = cur.email && cur.email !== me.email ? `${cur.by} 선생님이 ${stamp(cur.at)}에 표시한 항목입니다.\n` : '';
        const note = cur.note ? '이 항목의 메모도 함께 지워집니다.\n' : '';
        if ((other || note) && !(await confirm(`‘${title}’\n${other}${note}표시를 지울까요?`, '지우기'))) return;
      }
      if (state === 'done' && id === 'managers' && rolesLeft > 0) {
        if (!(await confirm(`아직 확인하지 않은 담당자 역할이 ${rolesLeft}개 있습니다.\n그래도 끝남으로 표시할까요?`, '끝남으로 표시'))) return;
      }
      const rec: IStepRecord | undefined = state ? { state, by: me.by, email: me.email, at: new Date().toISOString(), ...(cur && cur.note ? { note: cur.note } : {}) } : undefined;
      if (await save(id, cur, rec, state === 'done' ? '끝남 표시' : state === 'skip' ? '해당 없음 표시' : '표시 지움')) {
        if (state) setOpen((o) => ({ ...o, [id]: false }));
      }
    });

  const saveNote = (s: IYearStep, text: string): Promise<void> =>
    guarded(async () => {
      const cur = recs[s.id];
      if (!cur) return;
      const note = text.trim().slice(0, NOTE_MAX);
      const rec: IStepRecord = { ...cur };
      if (note) rec.note = note;
      else delete rec.note;
      if (await save(s.id, cur, rec, '메모')) setNoteEdit(undefined);
    });

  const download = async (): Promise<void> => {
    setDocBusy(true);
    setMsg(undefined);
    try {
      // 받기 직전 최신 기록으로(못 읽으면 화면의 기록으로)
      let latest = file;
      try {
        const my = ++seq.current;
        const r = await readChecklist(graph, data.settingsLoc);
        latest = r.file;
        if (my === seq.current) setFile(r.file);
      } catch {
        /* 화면 기록 사용 */
      }
      const yr = latest ? yearRecords(latest, year) : {};
      const now = new Date();
      const blob = await buildHandoverDocx({
        year,
        appName: props.appName,
        appVersion: APP_VERSION,
        madeBy: me.by,
        madeAt: now,
        recs: yr,
        roles: handoverRoles(config, data, year, yr),
        scopes: REQUIRED_SCOPES,
        extraScopes: EXTRA_SCOPES,
        test,
        ready: (s) => !s.pendingNote || goReady(s, props.tabs, props.parts),
        facts: [
          { label: '앱(운영)', value: props.appLink || 'Teams 앱 ‘대진고 편의 기능’ · https://gpchoi91.github.io/report-sorter/' },
          { label: '테스트 주소', value: 'https://gpchoi91.github.io/report-sorter/staging/ (Teams 앱 ‘대진고 편의 기능(테스트)’, 관리자만. 쓰기는 ‘(테스트)’ 폴더와 나와의 채팅으로만 감)' },
          { label: '학교 전체 설정', value: '앱 설정 폴더의 ‘편의 기능 설정.json’(⚙️ 관리 화면에서 바꿈). 체크 기록은 같은 폴더의 ‘새 학년도 체크리스트.json’' },
          { label: '앱 설정 폴더', value: data.settingsLoc.webUrl || '⚙️ 관리 › 파일·연결에서 확인' },
          { label: '보고서 저장 위치', value: `SharePoint 문서 › ${config.rootFolder} › {학년도} › {학년반(담임)} › {활동명} (학년도 폴더는 3월에 저절로 바뀜)` },
          { label: '학교 자료 폴더', value: `SharePoint 문서 › ${DATA_FOLDER}: 학생 통합 자료·선생님 통합 자료(운영). 테스트 주소는 같은 이름 뒤에 (테스트)가 붙은 폴더의 복사본. 지도별 당번표 세 파일은 ${APP_ROOT_FOLDER} 바로 아래 지금 자리 그대로. 예전 명단·시간표 파일은 그 자리에 그대로 두고 앱과 연결하지 않음(읽지도 쓰지도 않음). 그래서 통합 자료가 깨지면 모든 선생님 앱이 멈춥니다` },
          { label: '학생 시트 열', value: '학번·학년·반·번호·이름·MS 계정(학년도 뒤 두 자리_지금 학번@daejin.sen.hs.kr 형식, 학년 전환 때 바뀝니다)·센스쿨 계정(학기 초에 받은 센스쿨 아이디, 없으면 빈칸, 비밀번호는 적지 않음)·동아리·비고' },
          { label: '폴더 권한', value: '01. 학교 자료·01. 학교 자료(테스트): 상속을 끊고 선생님 그룹(지금은 ‘01. 교직원 라이선스’) 읽기, 관리자와 M365 간편 관리센터 담당자 편집. 지도 당번표 파일은 지금 권한 그대로' },
          { label: '소스와 배포', value: 'GitHub 저장소 gpchoi91/report-sorter. main에 올리면 테스트 주소에 반영, 운영은 GitHub › Actions › ‘운영 배포 / 되돌리기’로 올리고 되돌림. API(피클 연결)는 그 뒤 Actions › ‘API 서버(피클 연결)’를 production으로 돌려 같은 운영 버전 커밋으로 올림(시험은 내 컴퓨터에서 RS_APP_ENV=test)' },
          { label: '기본 관리자(잠김 대비)', value: `소스 config.ts의 feedbackEmail(${config.feedbackEmail || '없음'}). 관리자 목록이 비면 이 계정이 관리자가 됩니다` },
          { label: '예약 알림 흐름(Power Automate)', value: '‘예약 알림 보내기’ 흐름 권장 설정: ‘SharePoint 항목 가져오기’ 상위 개수 500, ‘각각에 적용’ 동시성 제어 켜기·병렬 3, 맨 위 반복(트리거) 동시성은 1 그대로(중복 발송 방지). 이렇게 하면 100명 예약도 7시 30분에 2~3분 안에 보내집니다. 흐름을 다시 만들거나 넘겨줄 때 같은 값으로 맞춥니다' },
          { label: '오류·개선 요청', value: '앱의 📮 오류·개선 요청은 관리자에게 갑니다' }
        ]
      });
      saveBlob(blob, handoverFileName(year, now));
      audit('admin', '인수인계 문서 받기', 1, String(year));
    } catch (e) {
      setMsg({ ok: false, text: `문서를 만들지 못했습니다. ${friendlyError(e)}` });
    } finally {
      setDocBusy(false);
    }
  };

  const goLink = (s: IYearStep): React.ReactElement | null => {
    if (s.go) {
      if (!goReady(s, props.tabs, props.parts)) return null;
      const go = s.go;
      return <Link onClick={() => props.onGo(go.tab, go.part)}>바로 가기 ›</Link>;
    }
    if (s.feature) {
      const f = s.feature;
      if (props.canOpen && props.onOpenFeature && props.canOpen(f)) return <Link onClick={() => props.onOpenFeature && props.onOpenFeature(f)}>기능 열기 ›</Link>;
    }
    return null;
  };

  const roleTable = (
    <div className={styles.tableWrap}>
      <table className={styles.table}>
        <thead>
          <tr>
            <th>역할</th>
            <th>지금 담당자</th>
            <th>상태</th>
          </tr>
        </thead>
        <tbody>
          {roles.map((ro) => {
            const st = roleStatus(ro);
            const cid = roleCheckId(ro.key);
            return (
              <tr key={ro.key}>
                <td>{ro.role}</td>
                <td>{ro.people.length ? ro.people.join(', ') : <span className={styles.badText}>(없음)</span>}</td>
                <td>
                  <span className={st.ok ? styles.ylOk : styles.ylWarn}>{st.text}</span>
                  {ro.changedAt && (
                    <div className={styles.muted} style={{ fontSize: 12 }}>
                      마지막으로 바꾼 때: {stamp(ro.changedAt)} {ro.changedBy || ''}
                      {ro.changedThisPrep ? ' (이번 준비 기간)' : ''}
                    </div>
                  )}
                  <div style={{ marginTop: 4, display: 'flex', flexWrap: 'wrap', gap: 6, alignItems: 'center' }}>
                    {!st.ok && (
                      <DefaultButton
                        text={ro.people.length ? '이 담당자로 확인' : '비워 둠 확인'}
                        disabled={off}
                        onClick={() => setState(cid, ro.role, 'done').catch(() => undefined)}
                      />
                    )}
                    {ro.confirmedAt && (
                      <Link disabled={off} onClick={() => setState(cid, ro.role, undefined).catch(() => undefined)}>
                        확인 지우기
                      </Link>
                    )}
                  </div>
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );

  let n = 0;
  return (
    <div className={styles.yl}>
      {confirmEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도마다 관리자가 할 일을 순서대로 모았습니다. 끝낸 항목에 표시하면 누가·언제 했는지 학년도별로 남습니다. <b>인수인계 문서</b>는 이 목록과 지금 담당자·권한으로 만들어지니, 관리자가 바뀔 때 받아서 넘겨 주세요.
      </p>
      {test && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          테스트 주소입니다. 여기서 한 표시는 테스트 설정 폴더에 저장되어 운영 화면에는 보이지 않습니다.
        </MessageBar>
      )}
      <div className={styles.filterRow} style={{ alignItems: 'center' }}>
        <span className={styles.muted}>학년도:</span>
        <Segment
          items={[base - 1, base, base + 1].map((y) => ({ key: y, text: `${y}학년도${y === base ? '(이번 준비)' : ''}` }))}
          value={year}
          onChange={(y) => {
            if (busy) return;
            setYear(y);
            setNoteEdit(undefined);
            setMsg(undefined);
            setOpen({});
          }}
        />
      </div>
      <div className={styles.ylTop}>
        <div className={styles.ylProgress}>
          <div>
            <b>{file ? `${pg.total}개 중 ${finished}개 끝남` : '기록을 읽는 중'}</b>
            {file && pg.skip > 0 && <span className={styles.muted}> (해당 없음 {pg.skip}개 포함)</span>}
            {file && !left && <span> · 모두 끝났습니다 🎉</span>}
          </div>
          <div
            className={styles.ylBar}
            role="progressbar"
            aria-label="새 학년도 체크리스트 진행"
            aria-valuemin={0}
            aria-valuemax={pg.total}
            aria-valuenow={finished}
            aria-valuetext={`${pg.total}개 중 ${finished}개 끝남`}
          >
            <span style={{ width: `${pg.total ? Math.round((finished / pg.total) * 100) : 0}%` }} />
          </div>
          {file && next && (
            <Link
              onClick={() => {
                const el = document.getElementById(`yl-${next.id}`);
                if (el) {
                  el.scrollIntoView({ behavior: 'smooth', block: 'start' });
                  const cb = el.querySelector('input') as HTMLInputElement | null;
                  if (cb) cb.focus({ preventScroll: true });
                }
              }}
            >
              다음 할 일: {steps.indexOf(next) + 1}. {next.title} ↓
            </Link>
          )}
        </div>
        <PrimaryButton
          iconProps={{ iconName: 'WordDocument' }}
          text={docBusy ? '만드는 중…' : '인수인계 문서 받기(Word)'}
          disabled={docBusy || !!busy}
          onClick={() => download().catch(() => undefined)}
        />
      </div>
      <div aria-live="polite">
        {broken && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            기록 파일(‘{CHECKLIST_FILE}’)이 깨져 있어 빈 기록으로 보여 줍니다. 처음 표시할 때 원래 파일은 ‘{CHECKLIST_BROKEN}’로 남겨 둡니다.
          </MessageBar>
        )}
        {loadErr && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 읽기" onClick={() => load().catch(() => undefined)} />}>
            체크 기록을 읽지 못했습니다. {loadErr} 표시는 다시 읽은 뒤에 할 수 있습니다. 문서는 기록 없이 받을 수 있습니다.
          </MessageBar>
        )}
        {msg && (
          <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)}>
            {msg.text}
          </MessageBar>
        )}
      </div>
      {!file && !loadErr && <Spinner label="체크 기록을 읽는 중..." />}
      {YEAR_GROUPS.map((g) => {
        const list = steps.filter((s) => s.group === g.key);
        if (!list.length) return null;
        const gDone = list.filter((s) => recs[s.id]).length;
        return (
          <section key={g.key} className={styles.ylGroup}>
            <h3 className={styles.sectionTitle}>
              {g.name}{' '}
              <span className={styles.ylGroupSub}>
                {g.when} · {list.length}개 중 {gDone}개 끝남
              </span>
            </h3>
            {list.map((s) => {
              n++;
              const r = recs[s.id];
              const editing = !!noteEdit && noteEdit.id === s.id;
              const collapsed = !!r && !open[s.id] && !editing;
              const link = goLink(s);
              const pending = !!s.pendingNote && !goReady(s, props.tabs, props.parts);
              return (
                <div key={s.id} id={`yl-${s.id}`} className={`${styles.ylItem} ${r ? (r.state === 'done' ? styles.ylDone : styles.ylSkip) : ''}`}>
                  <div className={styles.ylTitle}>
                    <b>
                      {n}. {s.title}
                    </b>
                    {s.when && <span className={styles.ylWhen}>{s.when}</span>}
                    {pending && <span className={styles.ylWhen}>화면 만드는 중</span>}
                    {r && (
                      <span className={styles.ylState}>
                        {r.state === 'done' ? '✔' : '— 해당 없음 ·'} {r.by} · {stamp(r.at)}
                      </span>
                    )}
                    {r && !editing && (
                      <Link onClick={() => setOpen({ ...open, [s.id]: !open[s.id] })} aria-expanded={!collapsed}>
                        {collapsed ? '자세히' : '접기'}
                      </Link>
                    )}
                  </div>
                  {!collapsed && (
                    <div className={styles.ylBody}>
                      <div>{s.what}</div>
                      <div>
                        <span className={styles.ylLabel}>위치</span> {s.where} {link}
                      </div>
                      {pending && (
                        <div>
                          <span className={styles.ylLabel}>지금은</span> {s.pendingNote}
                        </div>
                      )}
                      {s.perms && (
                        <div>
                          <span className={styles.ylLabel}>필요한 권한</span> {s.perms}
                        </div>
                      )}
                      {s.cautions && s.cautions.length > 0 && (
                        <div>
                          <span className={styles.ylLabel}>주의</span>
                          <ul className={styles.ylCautions}>
                            {s.cautions.map((c) => (
                              <li key={c}>{c}</li>
                            ))}
                          </ul>
                        </div>
                      )}
                      {s.id === 'managers' && (
                        <div>
                          <div className={rolesLeft ? styles.ylWarn : styles.ylOk} style={{ margin: '4px 0' }}>
                            {rolesLeft
                              ? `⚠ 아직 확인하지 않은 역할 ${rolesLeft}개: 담당자·권한에서 새 업무 분장대로 바꾼 뒤(그대로면 바꾸지 않고) 여기서 ‘이 담당자로 확인’을 누르세요.`
                              : '✔ 모든 역할을 확인했습니다.'}
                          </div>
                          {roleTable}
                        </div>
                      )}
                    </div>
                  )}
                  {r && r.note && !editing && <div className={styles.ylNote}>메모: {r.note}</div>}
                  {editing && noteEdit && (
                    <div className={styles.ylNoteEdit}>
                      <TextField
                        multiline
                        autoAdjustHeight
                        autoFocus
                        maxLength={NOTE_MAX}
                        value={noteEdit.text}
                        placeholder="다음 관리자에게 남길 말(예: 3월 2일 끝냄, 3학년 7반 담임 이메일 확인 필요)"
                        onChange={(_, v) => setNoteEdit({ id: s.id, text: v || '' })}
                        ariaLabel={`${s.title} 메모`}
                      />
                      <div className={styles.ylMeta}>
                        <PrimaryButton text="메모 저장" disabled={off} onClick={() => saveNote(s, noteEdit.text).catch(() => undefined)} />
                        <DefaultButton text="그만두기" onClick={() => setNoteEdit(undefined)} />
                      </div>
                    </div>
                  )}
                  <div className={styles.ylMeta}>
                    <Checkbox
                      label="끝남"
                      checked={!!r && r.state === 'done'}
                      disabled={off}
                      ariaLabel={`${n}. ${s.title} 끝남`}
                      onChange={(_, v) => setState(s.id, s.title, v ? 'done' : undefined).catch(() => undefined)}
                    />
                    {!r && s.optional && <DefaultButton text="해당 없음" disabled={off} onClick={() => setState(s.id, s.title, 'skip').catch(() => undefined)} />}
                    {r && r.state === 'skip' && <DefaultButton text="해당 없음 지우기" disabled={off} onClick={() => setState(s.id, s.title, undefined).catch(() => undefined)} />}
                    {r && !editing && (
                      <Link disabled={off} onClick={() => setNoteEdit({ id: s.id, text: r.note || '' })}>
                        {r.note ? '메모 고치기' : '메모 남기기'}
                      </Link>
                    )}
                    {busy === s.id && <Spinner size={SpinnerSize.small} ariaLabel="저장하는 중" />}
                  </div>
                </div>
              );
            })}
          </section>
        );
      })}
    </div>
  );
}
