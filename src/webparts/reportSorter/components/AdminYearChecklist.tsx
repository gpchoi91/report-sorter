import * as React from 'react';
import { Checkbox, DefaultButton, Link, MessageBar, MessageBarType, PrimaryButton, Spinner, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { readJson, writeJson } from '../services/store';
import { audit } from '../services/audit';
import { shortName } from '../services/classify';
import { shortStamp } from '../services/dates';
import { saveBlob } from '../services/download';
import { APP_VERSION, REQUIRED_SCOPES } from '../services/version';
import { roleRows } from '../services/roles';
import { Segment } from './LookupView';
import { useConfirm } from './Confirm';
import {
  CHECKLIST_FILE,
  IChecklistFile,
  IStepRecord,
  IYearStep,
  NOTE_MAX,
  StepState,
  YEAR_GROUPS,
  changedThisPrep,
  cleanChecklist,
  defaultChecklistYear,
  goReady,
  progress,
  withRecord,
  yearRecords
} from '../services/yearChecklist';
import { IHandoverRole, buildHandoverDocx, handoverFileName, orderedSteps } from '../services/handoverDoc';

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

/** 담당자 표와 문서에 쓰는 역할 줄 */
export function handoverRoles(config: IAppConfig, data: IAppData, year: number): IHandoverRole[] {
  return roleRows(config, data).map((r) => {
    const c = data.settings.changes && data.settings.changes[r.key];
    return {
      role: r.role,
      people: r.list.map((p) => p.name || p.email || '(이름 없음)'),
      changedBy: c && c.by,
      changedAt: c && c.at,
      changedThisPrep: changedThisPrep(c && c.at, year)
    };
  });
}

/** 관리 › 새 학년도 체크리스트(1.76.0): 학년도별로 누가·언제 했는지 남기고, 인수인계 Word 문서를 같은 목록으로 만든다 */
export function AdminYearChecklist(props: IProps): React.ReactElement {
  const { data, graph, config } = props;
  const base = defaultChecklistYear();
  const [year, setYear] = React.useState(base);
  const [file, setFile] = React.useState<IChecklistFile | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string } | undefined>();
  const [noteEdit, setNoteEdit] = React.useState<{ id: string; text: string } | undefined>();
  const [docBusy, setDocBusy] = React.useState(false);
  const [showRoles, setShowRoles] = React.useState(false);
  const [confirm, confirmEl] = useConfirm();
  const seq = React.useRef(0);

  const load = React.useCallback(async (): Promise<void> => {
    const my = ++seq.current;
    setLoadErr(undefined);
    try {
      const raw = await readJson<unknown>(graph, data.settingsLoc, CHECKLIST_FILE);
      if (my === seq.current) setFile(cleanChecklist(raw));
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
  const left = pg.total - pg.done - pg.skip;
  const me = { by: shortName(data.me.displayName), email: (data.me.mail || data.me.userPrincipalName || '').toLowerCase() };
  const roles = handoverRoles(config, data, year);
  const rolesLeft = roles.filter((r) => !r.changedThisPrep).length;

  /** 저장 직전에 다시 읽어 그 항목만 바꾼다(다른 관리자가 동시에 체크해도 지우지 않게) */
  const save = async (id: string, rec: IStepRecord | undefined, what: string): Promise<boolean> => {
    setBusy(id);
    setMsg(undefined);
    try {
      const latest = cleanChecklist(await readJson<unknown>(graph, data.settingsLoc, CHECKLIST_FILE));
      const next = withRecord(latest, year, id, rec);
      await writeJson(graph, data.settingsLoc, CHECKLIST_FILE, next);
      setFile(next);
      audit('admin', `새 학년도 체크리스트 ${what}`, 1, `${year} ${id}`);
      return true;
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다. ${friendlyError(e)} 잠시 뒤 다시 눌러 주세요.` });
      // 화면은 파일 그대로 다시 보이게
      load().catch(() => undefined);
      return false;
    } finally {
      setBusy(undefined);
    }
  };

  const setState = async (s: IYearStep, state: StepState | undefined): Promise<void> => {
    const cur = recs[s.id];
    if (!state && cur) {
      const other = cur.email && cur.email !== me.email ? `${cur.by} 선생님이 ${stamp(cur.at)}에 표시한 항목입니다.\n` : '';
      const note = cur.note ? '이 항목의 메모도 함께 지워집니다.\n' : '';
      if ((other || note) && !(await confirm(`${other}${note}표시를 지울까요?`, '지우기'))) return;
    }
    const rec: IStepRecord | undefined = state ? { state, by: me.by, email: me.email, at: new Date().toISOString(), ...(cur && cur.note ? { note: cur.note } : {}) } : undefined;
    await save(s.id, rec, state === 'done' ? '끝남 표시' : state === 'skip' ? '해당 없음 표시' : '표시 지움');
  };

  const saveNote = async (s: IYearStep, text: string): Promise<void> => {
    const cur = recs[s.id];
    if (!cur) return;
    const note = text.trim().slice(0, NOTE_MAX);
    const rec: IStepRecord = { ...cur };
    if (note) rec.note = note;
    else delete rec.note;
    if (await save(s.id, rec, '메모')) setNoteEdit(undefined);
  };

  const download = async (): Promise<void> => {
    setDocBusy(true);
    setMsg(undefined);
    try {
      // 받기 직전 최신 기록으로
      const latest = cleanChecklist(await readJson<unknown>(graph, data.settingsLoc, CHECKLIST_FILE));
      setFile(latest);
      const now = new Date();
      const blob = await buildHandoverDocx({
        year,
        appName: props.appName,
        appVersion: APP_VERSION,
        madeBy: me.by,
        madeAt: now,
        recs: yearRecords(latest, year),
        roles,
        scopes: REQUIRED_SCOPES,
        ready: (s) => !s.pendingNote || goReady(s, props.tabs, props.parts),
        facts: [
          { label: '앱 주소(운영)', value: props.appLink || 'Teams 앱 ‘대진고 편의 기능’' },
          { label: '테스트 주소', value: 'https://gpchoi91.github.io/report-sorter/staging/ (Teams 앱 ‘대진고 편의 기능(테스트)’, 관리자만)' },
          { label: '학교 전체 설정', value: '앱 설정 폴더의 ‘편의 기능 설정.json’(⚙️ 관리 화면에서 바꿈). 체크 기록은 같은 폴더 ‘새 학년도 체크리스트.json’' },
          { label: '앱 설정 폴더', value: data.settingsLoc.webUrl || '⚙️ 관리 › 파일·연결에서 확인' },
          { label: '보고서 저장 위치', value: `SharePoint 문서 › ${config.rootFolder} › {학년도} › {학년반(담임)} › {활동명} (학년도 폴더는 3월에 저절로 바뀜)` },
          { label: '소스와 배포', value: 'GitHub 저장소 gpchoi91/report-sorter. main에 올리면 테스트 주소에 반영, 운영은 Actions › ‘운영 배포 / 되돌리기’로 올리고 되돌림' },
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
      if (goReady(s, props.tabs, props.parts)) {
        const go = s.go;
        return <Link onClick={() => props.onGo(go.tab, go.part)}>바로 가기 ›</Link>;
      }
      return <span className={styles.muted}>(화면 만드는 중)</span>;
    }
    if (s.feature) {
      const f = s.feature;
      if (props.canOpen && props.onOpenFeature && props.canOpen(f)) return <Link onClick={() => props.onOpenFeature && props.onOpenFeature(f)}>기능 열기 ›</Link>;
      return <span className={styles.muted}>(처음 화면에서 이 기능을 여세요)</span>;
    }
    return null;
  };

  let n = 0;
  return (
    <div>
      {confirmEl}
      <p className={styles.muted} style={{ marginTop: 0 }}>
        새 학년도마다 관리자가 할 일을 순서대로 모았습니다. 끝낸 항목을 표시하면 누가·언제 했는지 학년도별로 남습니다. 아래 <b>인수인계 문서</b>는 이 목록과 지금 담당자·권한으로 만들어지니,
        관리자가 바뀔 때 받아서 넘겨 주세요.
      </p>
      <div className={styles.filterRow} style={{ alignItems: 'center' }}>
        <span className={styles.muted}>학년도:</span>
        <Segment
          items={[base - 1, base, base + 1].map((y) => ({ key: y, text: `${y}학년도${y === base ? '(이번 준비)' : ''}` }))}
          value={year}
          onChange={(y) => {
            setYear(y);
            setNoteEdit(undefined);
            setMsg(undefined);
          }}
        />
      </div>
      <div className={styles.ylTop}>
        <div className={styles.ylProgress} role="group" aria-label="진행">
          <b>
            {file ? `${pg.done + pg.skip} / ${pg.total}` : '…'}
          </b>{' '}
          <span className={styles.muted}>{file ? (left ? `남은 일 ${left}개` : '모두 끝났습니다 🎉') : '기록을 읽는 중'}</span>
          <div className={styles.ylBar} aria-hidden="true">
            <span style={{ width: `${pg.total ? Math.round(((pg.done + pg.skip) / pg.total) * 100) : 0}%` }} />
          </div>
        </div>
        <PrimaryButton iconProps={{ iconName: 'WordDocument' }} text={docBusy ? '만드는 중…' : '인수인계 문서 받기(Word)'} disabled={docBusy} onClick={() => download().catch(() => undefined)} />
      </div>
      {loadErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 읽기" onClick={() => load().catch(() => undefined)} />}>
          체크 기록을 읽지 못했습니다. {loadErr} 표시는 다시 읽은 뒤에 할 수 있습니다(문서 받기는 됩니다).
        </MessageBar>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {!file && !loadErr && <Spinner label="체크 기록을 읽는 중..." />}
      {YEAR_GROUPS.map((g) => {
        const list = steps.filter((s) => s.group === g.key);
        if (!list.length) return null;
        return (
          <section key={g.key} className={styles.ylGroup}>
            <h3 className={styles.sectionTitle}>
              {g.name} <span className={styles.muted} style={{ fontSize: 13, fontWeight: 400 }}>{g.when}</span>
            </h3>
            {list.map((s) => {
              n++;
              const r = recs[s.id];
              const off = !file || !!loadErr || !!busy;
              const editing = noteEdit && noteEdit.id === s.id;
              return (
                <div key={s.id} className={`${styles.ylItem} ${r ? (r.state === 'done' ? styles.ylDone : styles.ylSkip) : ''}`}>
                  <div className={styles.ylHead}>
                    <Checkbox
                      checked={!!r && r.state === 'done'}
                      disabled={off}
                      ariaLabel={`${n}. ${s.title} 끝남`}
                      onChange={(_, v) => setState(s, v ? 'done' : undefined).catch(() => undefined)}
                    />
                    <div className={styles.ylTitle}>
                      <b>
                        {n}. {s.title}
                      </b>
                      {s.when && <span className={styles.ylWhen}>{s.when}</span>}
                      {busy === s.id && <Spinner styles={{ root: { display: 'inline-block', marginLeft: 6 } }} />}
                    </div>
                  </div>
                  <div className={styles.ylBody}>
                    <div>{s.what}</div>
                    <div className={styles.muted}>
                      📍 {s.where} {goLink(s)}
                    </div>
                    {s.pendingNote && !goReady(s, props.tabs, props.parts) && <div className={styles.muted}>🛠 {s.pendingNote}</div>}
                    {s.perms && <div className={styles.muted}>🔑 {s.perms}</div>}
                    {s.cautions && s.cautions.length > 0 && (
                      <ul className={styles.ylCautions}>
                        {s.cautions.map((c) => (
                          <li key={c}>{c}</li>
                        ))}
                      </ul>
                    )}
                    {s.id === 'managers' && (
                      <div>
                        <Link onClick={() => setShowRoles(!showRoles)}>
                          {showRoles ? '역할별 담당자 접기' : `역할별 담당자 보기(이번 준비 기간에 안 바뀐 역할 ${rolesLeft}개)`}
                        </Link>
                        {showRoles && (
                          <div className={styles.tableWrap}>
                            <table className={styles.table}>
                              <thead>
                                <tr>
                                  <th>역할</th>
                                  <th>지금 담당자</th>
                                  <th>마지막으로 바꾼 때</th>
                                </tr>
                              </thead>
                              <tbody>
                                {roles.map((ro) => (
                                  <tr key={ro.role}>
                                    <td>{ro.role}</td>
                                    <td>{ro.people.length ? ro.people.join(', ') : <span className={styles.badText}>(없음)</span>}</td>
                                    <td>
                                      {ro.changedAt ? `${stamp(ro.changedAt)} ${ro.changedBy || ''}` : '기록 없음'}
                                      <br />
                                      {ro.changedThisPrep ? <span className={styles.okText}>이번 준비 기간에 바꿈</span> : <span className={styles.badText}>이번 준비 기간에 안 바뀜</span>}
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        )}
                      </div>
                    )}
                    <div className={styles.ylMeta}>
                      {r ? (
                        <span>
                          {r.state === 'done' ? '✅ 끝남' : '➖ 해당 없음'} · {r.by} · {stamp(r.at)}
                        </span>
                      ) : (
                        <span className={styles.muted}>아직 안 함</span>
                      )}
                      {!r && s.optional && <DefaultButton text="해당 없음" disabled={off} onClick={() => setState(s, 'skip').catch(() => undefined)} />}
                      {r && r.state === 'skip' && <DefaultButton text="해당 없음 지우기" disabled={off} onClick={() => setState(s, undefined).catch(() => undefined)} />}
                      {r && !editing && <Link disabled={off} onClick={() => setNoteEdit({ id: s.id, text: r.note || '' })}>{r.note ? '메모 고치기' : '메모 남기기'}</Link>}
                    </div>
                    {r && r.note && !editing && <div className={styles.ylNote}>📝 {r.note}</div>}
                    {r && editing && noteEdit && (
                      <div className={styles.ylNoteEdit}>
                        <TextField
                          multiline
                          autoAdjustHeight
                          maxLength={NOTE_MAX}
                          value={noteEdit.text}
                          placeholder="다음 관리자에게 남길 말(예: 3월 2일 끝냄, 3학년 7반 담임 이메일 확인 필요)"
                          onChange={(_, v) => setNoteEdit({ id: s.id, text: v || '' })}
                          ariaLabel={`${s.title} 메모`}
                        />
                        <div style={{ display: 'flex', gap: 6, marginTop: 4 }}>
                          <PrimaryButton text="메모 저장" disabled={off} onClick={() => saveNote(s, noteEdit.text).catch(() => undefined)} />
                          <DefaultButton text="그만두기" onClick={() => setNoteEdit(undefined)} />
                        </div>
                      </div>
                    )}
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
