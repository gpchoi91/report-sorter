import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { readJson, writeJson } from '../services/store';
import { shortName } from '../services/classify';
import { shortStamp } from '../services/dates';
import { audit } from '../services/audit';
import {
  DEPT_TILES,
  DeptTile,
  IDeptData,
  IDeptNotice,
  IDeptSpace,
  IDutyRow,
  MAX_BODY,
  MAX_TITLE,
  MAX_WORK,
  applyOp,
  cleanDept,
  deptFile,
  dutyState,
  emptyDept,
  isDeptManager,
  lower,
  newRowId,
  sortNotices,
  syncDutyRows
} from '../services/deptSpace';
import { tileVars } from './tint';
import { Sheet } from './Sheet';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';

export interface IDeptLinkable {
  key: string;
  icon: string;
  title: string;
  color: string;
}

interface IProps {
  graph: Graph;
  data: IAppData;
  dept: IDeptSpace;
  /** 학교 관리자 */
  admin: boolean;
  /** 바로가기로 고를 수 있는 기능(처음 화면 기능) */
  features: IDeptLinkable[];
  /** 지금 내가 열 수 있는 기능인지 */
  canOpen: (key: string) => boolean;
  onOpenFeature: (key: string) => void;
}

type Page = 'home' | DeptTile | 'manage';

/** 부서 공간: 부서 안 미니 처음 화면 + 부서 공지·업무 분장·자주 쓰는 기능·부서 관리 */
export function DeptSpaceView(props: IProps): React.ReactElement {
  const { graph, data, dept } = props;
  const myMail = lower(data.me.mail || data.me.userPrincipalName);
  const myName = shortName(data.me.displayName);
  const canManage = props.admin || isDeptManager(dept, myMail);
  const [page, setPage] = React.useState<Page>('home');
  const [doc, setDoc] = React.useState<IDeptData | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();

  const load = React.useCallback(() => {
    setErr(undefined);
    setDoc(undefined);
    readJson<unknown>(graph, data.settingsLoc, deptFile(dept.id))
      .then((raw) => setDoc(raw === undefined ? emptyDept() : cleanDept(raw)))
      .catch((e) => setErr(`부서 자료를 읽지 못했습니다: ${(e as Error).message}`));
  }, [graph, data.settingsLoc, dept.id]);
  React.useEffect(load, [load]);
  React.useEffect(() => {
    setPage('home');
    setMsg(undefined);
  }, [dept.id]);

  /** 최신 파일을 다시 읽어 바꿀 것만 얹어 저장(다른 분이 그사이 올린 것을 지우지 않게) */
  const save = async (op: (d: IDeptData) => IDeptData, what: string): Promise<boolean> => {
    setBusy(true);
    setMsg(undefined);
    try {
      const raw = await readJson<unknown>(graph, data.settingsLoc, deptFile(dept.id));
      const next = applyOp(raw === undefined ? emptyDept() : cleanDept(raw), op, myName);
      await writeJson(graph, data.settingsLoc, deptFile(dept.id), next);
      setDoc(next);
      audit('dept', `${dept.name} ${what}`);
      setMsg({ ok: true, text: `${what}을(를) 저장했습니다.` });
      return true;
    } catch (e) {
      setMsg({ ok: false, text: `저장하지 못했습니다: ${(e as Error).message}` });
      return false;
    } finally {
      setBusy(false);
    }
  };

  const shown = (k: DeptTile): boolean => !(doc && doc.hidden && doc.hidden[k]);
  const links = ((doc && doc.links) || []).filter((k) => props.features.some((f) => f.key === k) && props.canOpen(k));
  const tiles = DEPT_TILES.filter((t) => shown(t.key) && (t.key !== 'links' || links.length > 0));

  const back = (
    <button type="button" className={styles.folderBtn} onClick={() => { setPage('home'); setMsg(undefined); }}>
      ← {dept.name} 처음
    </button>
  );
  const title = (icon: string, t: string): React.ReactElement => (
    <div className={styles.groupRow} style={{ marginBottom: 8 }}>
      {back}
      <h2 style={{ margin: 0, fontSize: 20 }}>
        {icon} {dept.name} {t}
      </h2>
    </div>
  );

  return (
    <div>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}{' '}
          <button type="button" className={styles.linkBtn} onClick={load}>
            다시 읽기
          </button>
        </MessageBar>
      )}
      {!doc && !err && <Spinner size={SpinnerSize.large} label="부서 자료를 불러오는 중..." />}
      {doc && page === 'home' && (
        <>
          <div className={styles.welcome}>
            <div>
              <h2>
                {dept.icon} {dept.name}
              </h2>
              <p className={styles.muted} style={{ whiteSpace: 'pre-wrap' }}>
                {doc.intro || `${dept.name} 선생님들만 보는 공간입니다.`}
              </p>
            </div>
          </div>
          {props.admin && !dept.people.some((p) => lower(p.email) === myMail) && !isDeptManager(dept, myMail) && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline>
              관리자라서 이 부서 공간을 볼 수 있습니다(부서 인원은 아님).
            </MessageBar>
          )}
          <PinnedNotices doc={doc} onMore={() => setPage('notice')} show={shown('notice')} />
          <div className={styles.roleGrid}>
            {tiles.map((t) => (
              <button key={t.key} type="button" className={styles.roleCard} style={tileVars('#3f6fb5')} onClick={() => setPage(t.key)}>
                <div className={styles.icon} aria-hidden="true">
                  {t.icon}
                </div>
                <h2>{t.title}</h2>
                <p>{tileSummary(t.key, doc, myMail, links.length)}</p>
              </button>
            ))}
            {canManage && (
              <button type="button" className={styles.roleCard} style={tileVars('#4a5668')} onClick={() => setPage('manage')}>
                <div className={styles.icon} aria-hidden="true">
                  ⚙️
                </div>
                <h2>{dept.name} 관리</h2>
                <div className={styles.who}>부서 관리자</div>
                <p>부서 처음 화면 소개 글, 보일 기능, 자주 쓰는 기능, 업무 분장 표를 정합니다.</p>
              </button>
            )}
            {!tiles.length && !canManage && <p className={styles.muted}>아직 이 부서 공간에 보일 기능이 없습니다.</p>}
          </div>
        </>
      )}
      {doc && page === 'notice' && (
        <>
          {title('📢', '부서 공지')}
          <NoticePage doc={doc} canManage={canManage} busy={busy} myName={myName} myMail={myMail} save={save} />
        </>
      )}
      {doc && page === 'duties' && (
        <>
          {title('📋', '업무 분장')}
          <DutiesPage doc={doc} dept={dept} canManage={canManage} busy={busy} myMail={myMail} save={save} />
        </>
      )}
      {doc && page === 'links' && (
        <>
          {title('🔗', '자주 쓰는 기능')}
          <div className={styles.roleGrid}>
            {links.map((k) => {
              const f = props.features.find((x) => x.key === k) as IDeptLinkable;
              return (
                <button key={k} type="button" className={styles.roleCard} style={tileVars(f.color)} onClick={() => props.onOpenFeature(k)}>
                  <div className={styles.icon} aria-hidden="true">
                    {f.icon}
                  </div>
                  <h2>{f.title}</h2>
                </button>
              );
            })}
          </div>
        </>
      )}
      {doc && page === 'manage' && canManage && (
        <>
          {title('⚙️', '관리')}
          <ManagePage doc={doc} dept={dept} features={props.features} busy={busy} save={save} />
        </>
      )}
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
    </div>
  );
}

function tileSummary(k: DeptTile, doc: IDeptData, myMail: string, linkCount: number): string {
  if (k === 'notice') {
    const n = doc.notices.length;
    return n ? `공지 ${n}개 · 최근: ${sortNotices(doc.notices)[0].title || '(제목 없음)'}` : '아직 공지가 없습니다.';
  }
  if (k === 'duties') {
    const mine = doc.duties.find((r) => lower(r.email) === myMail);
    if (!mine) return doc.duties.length ? `부서 선생님 ${doc.duties.length}명의 업무를 봅니다.` : '아직 업무 분장 표가 없습니다.';
    const st = dutyState(mine);
    return st === 'todo' ? '내 업무를 확인해 주세요.' : st === 'changed' ? '내 업무가 바뀌었습니다. 다시 확인해 주세요.' : st === 'ok' ? '내 업무를 확인했습니다 ✔' : '내 업무가 아직 비어 있습니다.';
  }
  return `바로가기 ${linkCount}개`;
}

/** 부서 처음 화면 맨 위: 고정한 공지 */
function PinnedNotices(p: { doc: IDeptData; show: boolean; onMore: () => void }): React.ReactElement | null {
  if (!p.show) return null;
  const pins = sortNotices(p.doc.notices).filter((n) => n.pin);
  if (!pins.length) return null;
  return (
    <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 } }}>
      {pins.slice(0, 3).map((n) => (
        <div key={n.id}>
          📌 <b>{n.title}</b>
          {n.body && <span style={{ whiteSpace: 'pre-wrap' }}> — {n.body.length > 120 ? `${n.body.slice(0, 120)}…` : n.body}</span>}
        </div>
      ))}
      <button type="button" className={styles.linkBtn} onClick={p.onMore}>
        공지 모두 보기
      </button>
    </MessageBar>
  );
}

type Saver = (op: (d: IDeptData) => IDeptData, what: string) => Promise<boolean>;

function NoticePage(p: { doc: IDeptData; canManage: boolean; busy: boolean; myName: string; myMail: string; save: Saver }): React.ReactElement {
  const [edit, setEdit] = React.useState<IDeptNotice | undefined>();
  const [ask, confirmEl] = useConfirm();
  const list = sortNotices(p.doc.notices);
  const mineOrManager = (n: IDeptNotice): boolean => p.canManage || lower(n.email) === p.myMail;
  return (
    <div>
      {p.canManage && (
        <div className={styles.groupRow}>
          <PrimaryButton text="＋ 새 공지" disabled={p.busy} onClick={() => setEdit({ id: '', title: '', body: '', by: p.myName, email: p.myMail, at: '' })} />
        </div>
      )}
      {!list.length && <p className={styles.muted}>아직 공지가 없습니다.{p.canManage ? ' ‘＋ 새 공지’로 올려 주세요.' : ''}</p>}
      {list.map((n) => (
        <div key={n.id} className={styles.txBox} style={{ display: 'block' }}>
          <div className={styles.groupRow} style={{ margin: 0 }}>
            <b style={{ fontSize: 16 }}>
              {n.pin ? '📌 ' : ''}
              {n.title || '(제목 없음)'}
            </b>
            <span className={styles.spacer} />
            <span className={styles.muted} style={{ fontSize: 13 }}>
              {n.by} · {n.at ? shortStamp(new Date(n.at)) : ''}
              {n.editedAt ? ' (고침)' : ''}
            </span>
          </div>
          {n.body && <p style={{ whiteSpace: 'pre-wrap', wordBreak: 'keep-all', overflowWrap: 'break-word', margin: '6px 0 0' }}>{n.body}</p>}
          {mineOrManager(n) && p.canManage && (
            <div className={styles.groupRow} style={{ marginTop: 6 }}>
              <DefaultButton text="고치기" disabled={p.busy} onClick={() => setEdit(n)} />
              <DefaultButton
                text="지우기"
                disabled={p.busy}
                onClick={async () => {
                  if (await ask(`‘${n.title || '(제목 없음)'}’ 공지를 지울까요?`, '지우기')) await p.save((d) => ({ ...d, notices: d.notices.filter((x) => x.id !== n.id) }), '공지 지우기');
                }}
              />
            </div>
          )}
        </div>
      ))}
      {edit && <NoticeEditor init={edit} busy={p.busy} onClose={() => setEdit(undefined)} save={p.save} myName={p.myName} myMail={p.myMail} />}
      {confirmEl}
    </div>
  );
}

function NoticeEditor(p: { init: IDeptNotice; busy: boolean; myName: string; myMail: string; onClose: () => void; save: Saver }): React.ReactElement {
  const [title, setTitle] = React.useState(p.init.title);
  const [body, setBody] = React.useState(p.init.body);
  const [pin, setPin] = React.useState(!!p.init.pin);
  const dirty = title !== p.init.title || body !== p.init.body || pin !== !!p.init.pin;
  useLeaveGuard(dirty);
  const [ask, confirmEl] = useConfirm();
  const close = async (): Promise<void> => {
    if (dirty && !(await ask('쓰던 공지를 버리고 닫을까요?', '버리기'))) return;
    p.onClose();
  };
  const ok = (title.trim() || body.trim()) && !p.busy;
  const submit = async (): Promise<void> => {
    const now = new Date().toISOString();
    const isNew = !p.init.id;
    const n: IDeptNotice = isNew
      ? { id: newRowId(), title: title.trim(), body: body.trim(), pin: pin || undefined, by: p.myName, email: p.myMail, at: now }
      : { ...p.init, title: title.trim(), body: body.trim(), pin: pin || undefined, editedAt: now };
    const done = await p.save(
      (d) => {
        if (isNew) return { ...d, notices: [n].concat(d.notices) };
        // 그사이 지워진 공지는 다시 살리지 않는다
        return { ...d, notices: d.notices.map((x) => (x.id === n.id ? n : x)) };
      },
      isNew ? '공지 올리기' : '공지 고치기'
    );
    if (done) p.onClose();
  };
  return (
    <Sheet
      title={p.init.id ? '공지 고치기' : '새 공지'}
      onClose={() => close()}
      busy={p.busy}
      width={620}
      footer={
        <>
          <DefaultButton text="닫기" disabled={p.busy} onClick={() => close()} />
          <PrimaryButton text={p.busy ? '저장하는 중...' : '저장'} disabled={!ok} onClick={() => submit()} />
        </>
      }
    >
      <TextField label="제목" value={title} maxLength={MAX_TITLE} onChange={(_, v) => setTitle(v || '')} />
      <TextField label="내용" value={body} multiline autoAdjustHeight rows={6} maxLength={MAX_BODY} onChange={(_, v) => setBody(v || '')} />
      <Checkbox label="📌 부서 처음 화면 맨 위에 고정" checked={pin} onChange={(_, v) => setPin(!!v)} styles={{ root: { marginTop: 10 } }} />
      {confirmEl}
    </Sheet>
  );
}

function DutiesPage(p: { doc: IDeptData; dept: IDeptSpace; canManage: boolean; busy: boolean; myMail: string; save: Saver }): React.ReactElement {
  const rows = p.doc.duties;
  const mine = rows.find((r) => lower(r.email) === p.myMail);
  const confirmMine = (): Promise<boolean> =>
    p.save(
      (d) => ({
        ...d,
        duties: d.duties.map((r) => (lower(r.email) === p.myMail ? { ...r, okAt: new Date().toISOString(), okWork: r.work } : r))
      }),
      '내 업무 확인'
    );
  const okCount = rows.filter((r) => dutyState(r) === 'ok').length;
  const needCount = rows.filter((r) => dutyState(r) !== 'none').length;
  return (
    <div>
      {mine && dutyState(mine) !== 'none' && (
        <MessageBar messageBarType={dutyState(mine) === 'ok' ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          <b>내 업무</b>
          <div style={{ whiteSpace: 'pre-wrap', margin: '4px 0' }}>{mine.work}</div>
          {dutyState(mine) === 'ok' ? (
            <span>✔ {mine.okAt ? shortStamp(new Date(mine.okAt)) : ''}에 확인했습니다.</span>
          ) : (
            <PrimaryButton text={dutyState(mine) === 'changed' ? '바뀐 업무 확인했습니다' : '내 업무 확인했습니다'} disabled={p.busy} onClick={() => confirmMine()} />
          )}
        </MessageBar>
      )}
      {!rows.length && <p className={styles.muted}>아직 업무 분장 표가 없습니다.{p.canManage ? ' ⚙️ 부서 관리 › 업무 분장 표에서 만듭니다.' : ''}</p>}
      {rows.length > 0 && (
        <>
          <p className={styles.muted} style={{ margin: '0 0 6px' }}>
            확인한 선생님 {okCount}/{needCount}명
          </p>
          <div style={{ overflowX: 'auto' }}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th style={{ whiteSpace: 'nowrap' }}>선생님</th>
                  <th>맡은 업무</th>
                  <th style={{ whiteSpace: 'nowrap' }}>확인</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((r) => {
                  const st = dutyState(r);
                  return (
                    <tr key={r.id} style={lower(r.email) === p.myMail ? { fontWeight: 600 } : undefined}>
                      <td style={{ whiteSpace: 'nowrap' }}>{r.name}</td>
                      <td style={{ whiteSpace: 'pre-wrap', wordBreak: 'keep-all', overflowWrap: 'break-word' }}>{r.work || <span className={styles.muted}>(비어 있음)</span>}</td>
                      <td style={{ whiteSpace: 'nowrap' }}>{st === 'ok' ? '✔ 확인' : st === 'changed' ? '↻ 바뀜' : st === 'todo' ? '아직' : ''}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </>
      )}
    </div>
  );
}

function ManagePage(p: { doc: IDeptData; dept: IDeptSpace; features: IDeptLinkable[]; busy: boolean; save: Saver }): React.ReactElement {
  const { doc, dept } = p;
  const [intro, setIntro] = React.useState(doc.intro || '');
  const [hidden, setHidden] = React.useState<{ [k: string]: boolean }>(doc.hidden || {});
  const [links, setLinks] = React.useState<string[]>(doc.links || []);
  const [rows, setRows] = React.useState<IDutyRow[]>(doc.duties);
  const [ask, confirmEl] = useConfirm();
  const startRows = React.useRef(JSON.stringify(doc.duties.map((r) => [r.id, r.name, r.email, r.work])));
  const rowsDirty = JSON.stringify(rows.map((r) => [r.id, r.name, r.email, r.work])) !== startRows.current;
  const setDirty = intro !== (doc.intro || '') || JSON.stringify(hidden) !== JSON.stringify(doc.hidden || {}) || JSON.stringify(links) !== JSON.stringify(doc.links || []);
  useLeaveGuard(rowsDirty || setDirty);

  const saveScreen = (): void => {
    const h: { [k: string]: boolean } = {};
    Object.keys(hidden).forEach((k) => hidden[k] && (h[k] = true));
    p.save(
      (d) => {
        const n: IDeptData = { ...d, links: links.slice() };
        if (intro.trim()) n.intro = intro.trim().slice(0, 1000);
        else delete n.intro;
        if (Object.keys(h).length) n.hidden = h;
        else delete n.hidden;
        return n;
      },
      '부서 처음 화면 설정'
    ).catch(() => undefined);
  };
  const saveRows = async (): Promise<void> => {
    const ok = await p.save(
      (d) => {
        // 그사이 선생님이 누른 '확인'은 살리고, 업무 글이 바뀐 줄은 다시 확인하게 둔다(dutyState가 okWork와 비교)
        const byId: { [id: string]: IDutyRow } = {};
        d.duties.forEach((r) => (byId[r.id] = r));
        return {
          ...d,
          duties: rows
            .filter((r) => r.name.trim())
            .map((r) => {
              const cur = byId[r.id];
              return { ...r, name: r.name.trim(), work: r.work.slice(0, MAX_WORK), okAt: cur ? cur.okAt : r.okAt, okWork: cur ? cur.okWork : r.okWork };
            })
        };
      },
      '업무 분장 표'
    );
    if (ok) startRows.current = JSON.stringify(rows.map((r) => [r.id, r.name, r.email, r.work]));
  };
  const missing = dept.people.filter((pp) => !rows.some((r) => (pp.email ? lower(r.email) === lower(pp.email) : r.name === pp.name)));
  const left = rows.filter((r) => r.email && !dept.people.some((pp) => lower(pp.email) === lower(r.email)));

  return (
    <div>
      <h3 className={styles.mySetHead}>🏠 부서 처음 화면</h3>
      <TextField label="맨 위 소개 글(비우면 기본 글)" value={intro} multiline autoAdjustHeight rows={2} maxLength={1000} onChange={(_, v) => setIntro(v || '')} />
      <div style={{ margin: '10px 0 4px' }}>
        <b>보일 기능</b>
      </div>
      <div className={styles.todayPick}>
        {DEPT_TILES.map((t) => (
          <label key={t.key} className={styles.todayPickItem}>
            <input type="checkbox" checked={!hidden[t.key]} onChange={() => setHidden({ ...hidden, [t.key]: !hidden[t.key] })} /> {t.icon} {t.title}
          </label>
        ))}
      </div>
      <div style={{ margin: '10px 0 4px' }}>
        <b>🔗 자주 쓰는 기능(바로가기)</b>
        <span className={styles.muted}> — 고른 기능 중 그 선생님이 쓸 수 있는 것만 보입니다.</span>
      </div>
      <div className={styles.todayPick}>
        {p.features.map((f) => (
          <label key={f.key} className={styles.todayPickItem}>
            <input type="checkbox" checked={links.indexOf(f.key) >= 0} onChange={() => setLinks(links.indexOf(f.key) >= 0 ? links.filter((k) => k !== f.key) : links.concat(f.key))} /> {f.icon} {f.title}
          </label>
        ))}
      </div>
      <div className={styles.groupRow} style={{ marginTop: 8 }}>
        <span className={styles.spacer} />
        {setDirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        <PrimaryButton text="처음 화면 설정 저장" disabled={p.busy || !setDirty} onClick={saveScreen} />
      </div>

      <h3 className={styles.mySetHead}>📋 업무 분장 표</h3>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        선생님마다 맡은 업무를 적습니다. 업무 글을 바꾸면 그 선생님은 다시 ‘확인’을 눌러야 합니다.
      </p>
      {missing.length > 0 && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 6 } }}>
          부서 인원 중 표에 없는 분: {missing.map((x) => x.name).join(', ')}{' '}
          <button type="button" className={styles.linkBtn} onClick={() => setRows(syncDutyRows(rows, dept.people))}>
            표에 더하기
          </button>
        </MessageBar>
      )}
      {left.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 6 } }}>
          지금 부서 인원이 아닌 분: {left.map((x) => x.name).join(', ')} — 떠나셨으면 줄을 지워 주세요.
        </MessageBar>
      )}
      {rows.map((r, i) => (
        <div key={r.id} className={styles.txBox} style={{ display: 'flex', gap: 8, alignItems: 'flex-start', flexWrap: 'wrap', marginTop: 8 }}>
          <TextField ariaLabel="선생님 이름" value={r.name} disabled={!!r.email} onChange={(_, v) => setRows(rows.map((x, j) => (j === i ? { ...x, name: v || '' } : x)))} styles={{ root: { width: 130 } }} />
          <TextField
            ariaLabel={`${r.name} 맡은 업무`}
            placeholder="맡은 업무(여러 줄 가능)"
            value={r.work}
            multiline
            autoAdjustHeight
            rows={2}
            maxLength={MAX_WORK}
            onChange={(_, v) => setRows(rows.map((x, j) => (j === i ? { ...x, work: v || '' } : x)))}
            styles={{ root: { flex: 1, minWidth: 200 } }}
          />
          <button
            type="button"
            className={styles.ceBtn}
            title="줄 지우기"
            aria-label={`${r.name} 줄 지우기`}
            onClick={async () => {
              if (await ask(`${r.name || '(이름 없음)'} 선생님 줄을 지울까요?`, '지우기')) setRows(rows.filter((_, j) => j !== i));
            }}
          >
            🗑
          </button>
        </div>
      ))}
      <div className={styles.groupRow} style={{ marginTop: 8 }}>
        <DefaultButton text="＋ 줄 더하기(부서 밖 선생님)" onClick={() => setRows(rows.concat({ id: newRowId(), name: '', work: '' }))} />
        <span className={styles.spacer} />
        {rowsDirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        <PrimaryButton text="업무 분장 표 저장" disabled={p.busy || !rowsDirty} onClick={() => saveRows()} />
      </div>

      <h3 className={styles.mySetHead}>👥 부서 인원·부서 관리자</h3>
      <p style={{ margin: '0 0 4px' }}>
        부서 인원({dept.people.length}명): {dept.people.length ? dept.people.map((x) => x.name).join(', ') : <span className={styles.muted}>없음</span>}
      </p>
      <p style={{ margin: '0 0 4px' }}>
        부서 관리자: {dept.managers.length ? dept.managers.map((x) => x.name).join(', ') : <span className={styles.muted}>없음(학교 관리자만)</span>}
      </p>
      <p className={styles.muted} style={{ margin: 0 }}>
        부서 인원과 부서 관리자는 학교 관리자가 ⚙️ 관리 › 부서 공간에서 바꿉니다.
      </p>
      {confirmEl}
    </div>
  );
}
