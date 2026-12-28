import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { FeatureMode, IAppData, IAppSettings, deptOpensNow, saveSettingsAs } from '../services/config';
import { Graph, friendlyError } from '../services/graph';
import { IJsonTag, StoreConflictError, readJsonTagged, readText, userGet, userSet, writeJson, writeJsonIf } from '../services/store';
import { shortName } from '../services/classify';
import { isoDate, shortStamp } from '../services/dates';
import { audit } from '../services/audit';
import {
  DEPT_OPENABLE,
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
  clearOldNotices,
  confirmDuty,
  deptFile,
  deptOpens,
  dutyCounts,
  dutyState,
  emptyDept,
  isDeptManager,
  lower,
  mergeDutyRows,
  myDutyRow,
  newRowId,
  resetConfirms,
  sortNotices,
  syncDutyRows
} from '../services/deptSpace';
import { tileVars } from './tint';
import { Sheet } from './Sheet';
import { useConfirm } from './Confirm';
import { follow, followKeys, same, useFollow } from './follow';
import { askStay, useCloseGuard, useLeaveGuard } from './useLeaveGuard';

export interface IDeptLinkable {
  key: string;
  icon: string;
  title: string;
  /** 처음 화면 타일과 같은 설명 글 */
  desc?: string;
  color: string;
  /** 지금 누구에게 연 기능인지(⚙️ 관리 › 기능 켜기·끄기) */
  mode?: FeatureMode;
}
/** 부서에 넣으면 그 부서 선생님께 열리는 담당자용 기능인가('관리자만'으로 닫은 동안은 열리지 않음) */
const opensHere = (f: IDeptLinkable): boolean => f.mode === 'managers' && DEPT_OPENABLE.indexOf(f.key) >= 0;

interface IProps {
  graph: Graph;
  data: IAppData;
  dept: IDeptSpace;
  /** 학교 관리자 */
  admin: boolean;
  /** 자주 쓰는 기능으로 고를 수 있는 기능(처음 화면 기능) */
  features: IDeptLinkable[];
  /** 지금 내가 열 수 있는 기능인지 */
  canOpen: (key: string) => boolean;
  onOpenFeature: (key: string) => void;
  /** 담당자용 기능을 이 부서에 열거나 닫아 설정을 저장한 뒤 */
  onSettings?: (s: IAppSettings) => void;
  /** 부서 관리 화면에 저장하지 않은 변경이 있는지(위쪽 '← 처음 화면'으로 나갈 때 묻게) */
  onDirty?: (dirty: boolean) => void;
}

/** 눌러 들어가는 부서 화면('자주 쓰는 기능'은 따로 들어가지 않고 처음 화면에 바로 보인다, 2.4.39) */
type DeptPage = Exclude<DeptTile, 'links'>;
type Page = 'home' | DeptPage | 'manage';

/** 단어 중간에서 줄이 바뀌지 않게(긴 글) */
const KW: React.CSSProperties = { whiteSpace: 'pre-wrap', wordBreak: 'keep-all', overflowWrap: 'break-word' };

/** 저장할 때 op가 글자를 돌려주면 저장하지 않고 그 글을 알린다 */
type Op = (d: IDeptData) => IDeptData | string;
/** 담당자용 기능 열고 닫기: 씀, 바꿀 것 없음, 다른 관리자가 그사이 바꿔 건너뜀(나머지는 저장해도 됨), 못 씀 */
type OpensSaved = 'saved' | 'same' | 'stale' | 'fail';
type Saver = (op: Op, done: string, verify?: (d: IDeptData) => boolean) => Promise<boolean>;

const wait = (ms: number): Promise<void> => new Promise((resolve) => window.setTimeout(resolve, ms));

/** 부서 파일 읽기: 없으면 빈 자료, 깨진 JSON이면 { broken } */
async function readDept(graph: Graph, data: IAppData, id: string): Promise<{ doc?: IDeptData; broken?: string }> {
  const text = await readText(graph, data.settingsLoc, deptFile(id));
  if (text === undefined || !text.trim()) return { doc: emptyDept() };
  try {
    return { doc: cleanDept(JSON.parse(text)) };
  } catch {
    return { broken: text };
  }
}

/** 판(eTag)과 함께 읽기(저장할 때 그사이 바뀌었으면 덮어쓰지 않게, U-33) */
async function readDeptTagged(graph: Graph, data: IAppData, id: string): Promise<{ doc?: IDeptData; broken?: string; tag?: IJsonTag }> {
  let r: { value: unknown; tag: IJsonTag | undefined };
  try {
    r = await readJsonTagged<unknown>(graph, data.settingsLoc, deptFile(id));
  } catch (e) {
    if (e instanceof SyntaxError) return { broken: '(깨진 파일)' };
    throw e;
  }
  if (r.value === undefined) return { doc: emptyDept(), tag: r.tag };
  return { doc: cleanDept(r.value as IDeptData), tag: r.tag };
}

/** 부서에 보일 기능: 부서 파일에서 고른 것 + 학교 관리자가 이 부서에 연 것 */
const withOpens = (doc: IDeptData | undefined, opens: string[]): string[] => {
  const l = (doc && doc.links) || [];
  return l.concat(opens.filter((k) => l.indexOf(k) < 0));
};

/** 부서 공간: 부서 안 미니 처음 화면(부서 공지·업무 분장·등록한 기능·부서 관리 타일) */
export function DeptSpaceView(props: IProps): React.ReactElement {
  const { graph, data, dept } = props;
  const myMail = lower(data.me.mail || data.me.userPrincipalName);
  const myName = shortName(data.me.displayName);
  const canManage = props.admin || isDeptManager(dept, myMail);
  const [page, setPage] = React.useState<Page>('home');
  const [doc, setDoc] = React.useState<IDeptData | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [broken, setBroken] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy, 'dept');
  const [msg, setMsg] = React.useState<{ ok: boolean; text: string }>();
  const [ask, confirmEl] = useConfirm();
  const alive = React.useRef(true);
  const loadNo = React.useRef(0);
  /** 부서 관리 화면에 저장하지 않은 변경이 있는지(나갈 때 묻기) */
  const dirtyRef = React.useRef(false);
  const setDirtyRef = (d: boolean): void => {
    dirtyRef.current = d;
    if (props.onDirty) props.onDirty(d);
  };
  const clearDirty = (): void => setDirtyRef(false);
  React.useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
      if (props.onDirty) props.onDirty(false);
    };
  }, []);

  const load = React.useCallback(() => {
    const no = ++loadNo.current;
    setErr(undefined);
    setBroken(undefined);
    setDoc(undefined);
    readDept(graph, data, dept.id)
      .then((r) => {
        if (!alive.current || no !== loadNo.current) return;
        if (r.broken !== undefined) setBroken(r.broken);
        else setDoc(r.doc);
      })
      .catch((e) => alive.current && no === loadNo.current && setErr(`부서 자료를 읽지 못했습니다: ${friendlyError(e)}`));
  }, [graph, data.settingsLoc, dept.id]);
  React.useEffect(load, [load]);

  const opens = deptOpens(data.settings, dept.id);
  /** 이 화면을 연 뒤 다른 관리자가 이 부서에 연 기능을 바꿨는가(옛 화면에서 빼거나 넣은 것이 말없이 안 먹지 않게) */
  const opensStale = async (): Promise<boolean> => {
    if (!props.admin) return false;
    const differs = async (): Promise<boolean> => {
      const now = await deptOpensNow(graph, data.settingsLoc, dept.id);
      return !!now && JSON.stringify(now) !== JSON.stringify(opens);
    };
    if (!(await differs())) return false;
    // 막 저장한 뒤에는 잠깐 옛 값이 읽힐 수 있어 한 번 더 본다
    await wait(1500);
    return differs();
  };

  const go = async (p: Page): Promise<void> => {
    if (!(await askStay(ask, 'dept'))) return;
    if (dirtyRef.current && !(await ask('저장하지 않은 변경이 있습니다. 저장하지 않고 나갈까요?', '나가기'))) return;
    clearDirty();
    setMsg(undefined);
    setPage(p);
    if (p === 'notice') {
      // 공지를 본 때(처음 화면 '새 공지' 표시를 지움)
      const seen = { ...(userGet('deptSeen') || {}) };
      seen[dept.id] = new Date().toISOString();
      userSet('deptSeen', seen);
    }
  };
  const reload = async (): Promise<void> => {
    if (dirtyRef.current && !(await ask('저장하지 않은 변경이 있습니다. 버리고 새로 읽을까요?', '새로 읽기'))) return;
    clearDirty();
    load();
  };

  /**
   * 최신 파일을 다시 읽어 바꿀 것만 얹어 저장한다(다른 분이 그사이 올린 것을 지우지 않게).
   * 여러 분이 거의 동시에 저장하면 늦게 쓴 쪽만 남을 수 있어, 쓴 뒤 다시 읽어 내 변경이 들어 있는지 보고 없으면 다시 얹는다(최대 3번).
   */
  const save: Saver = async (op, done) => {
    setBusy(true);
    setMsg(undefined);
    try {
      for (let attempt = 0; attempt < 3; attempt++) {
        // 판과 함께 읽고, 그 판일 때만 쓴다. 그사이 다른 분이 저장했으면 다시 읽어 내 변경을 다시 얹는다(U-33)
        const r = await readDeptTagged(graph, data, dept.id);
        if (r.broken !== undefined) throw new Error('부서 자료 파일이 깨져 있습니다. 부서 공간을 다시 열어 주세요.');
        const out = op(r.doc || emptyDept());
        if (typeof out === 'string') {
          if (alive.current) {
            setDoc(r.doc);
            setMsg({ ok: false, text: out });
          }
          return false;
        }
        const next = applyOp(out, (d) => d, myName);
        try {
          await writeJsonIf(graph, data.settingsLoc, deptFile(dept.id), next, r.tag);
        } catch (e) {
          if (!(e instanceof StoreConflictError)) throw e;
          if (attempt === 2) {
            const back = await readDept(graph, data, dept.id).catch(() => undefined);
            if (alive.current && back && back.doc) setDoc(back.doc);
            throw new Error('다른 선생님과 동시에 저장되어 반영되지 않았습니다. 지금 내용을 확인하고 다시 눌러 주세요.');
          }
          await wait(300 + Math.floor(Math.random() * 500));
          continue;
        }
        if (alive.current) setDoc(next);
        break;
      }
      audit('dept', `${dept.name}: ${done || '내 업무 확인'}`);
      // 빈 글이면 안내를 띄우지 않는다(내 업무 확인은 위 상자가 바로 바뀜)
      if (alive.current && done) setMsg({ ok: true, text: done });
      return true;
    } catch (e) {
      if (alive.current) setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
      return false;
    } finally {
      if (alive.current) setBusy(false);
    }
  };

  /**
   * 담당자용 기능을 이 부서 선생님께 열거나 닫는다(학교 관리자만). 부서 파일은 부서 관리자도 고칠 수 있어
   * 여는 것은 학교 설정에 따로 적는다
   */
  const saveOpens = async (next: string[], mine: boolean): Promise<OpensSaved> => {
    if (!props.admin) return 'fail';
    setBusy(true);
    setMsg(undefined);
    try {
      if (await opensStale()) {
        // 내가 담당자용 기능을 건드리지 않았으면 그대로 두고 나머지(소개 글 등)만 저장한다
        if (mine && alive.current) setMsg({ ok: false, text: '다른 관리자가 그사이 이 부서에 연 기능을 바꿨습니다. 앱을 새로 고친 뒤 다시 정해 주세요.' });
        return mine ? 'fail' : 'stale';
      }
      if (JSON.stringify(next) === JSON.stringify(opens)) return 'same';
      const sp = data.settings.deptSpaces || {};
      const r = await saveSettingsAs(graph, data, { ...data.settings, deptSpaces: { ...sp, [dept.id]: { ...(sp[dept.id] || {}), opens: next } } }, `deptOpens.${dept.id}`, myName);
      if (props.onSettings) props.onSettings(r);
      // 내가 더하고 뺀 것이 그대로 들어갔는지(다른 관리자가 그사이 더한 것은 함께 남는다)
      const got = deptOpens(r, dept.id);
      if (DEPT_OPENABLE.some((k) => (next.indexOf(k) >= 0) !== (opens.indexOf(k) >= 0) && (got.indexOf(k) >= 0) !== (next.indexOf(k) >= 0))) throw new Error('설정에 반영되지 않았습니다. 새로 읽고 다시 저장해 주세요.');
      audit('admin', `부서에 연 기능 바꿈: ${dept.name}`, next.length, props.features.filter((f) => next.indexOf(f.key) >= 0).map((f) => f.title).join(', '));
      return 'saved';
    } catch (e) {
      if (alive.current) setMsg({ ok: false, text: `저장하지 못했습니다: ${friendlyError(e)}` });
      return 'fail';
    } finally {
      if (alive.current) setBusy(false);
    }
  };

  /** 깨진 파일: 원래 글을 보관 파일로 남기고 빈 자료로 새로 시작(부서 관리자·관리자) */
  const restart = async (): Promise<void> => {
    if (broken === undefined) return;
    if (!(await ask('부서 자료 파일이 깨져 읽을 수 없습니다. 원래 파일은 ‘깨진 파일’로 따로 남기고 빈 자료로 새로 시작할까요?', '새로 시작'))) return;
    setBusy(true);
    try {
      await writeJson(graph, data.settingsLoc, deptFile(dept.id).replace(/\.json$/, ` 깨진 파일 ${isoDate()}.json`), { raw: broken, savedAt: new Date().toISOString() });
      await writeJson(graph, data.settingsLoc, deptFile(dept.id), applyOp(emptyDept(), (d) => d, myName));
      audit('dept', `${dept.name}: 깨진 자료 파일 새로 시작`);
      load();
    } catch (e) {
      setErr(`새로 시작하지 못했습니다: ${friendlyError(e)}`);
    } finally {
      setBusy(false);
    }
  };

  const shown = (k: DeptTile): boolean => !(doc && doc.hidden && doc.hidden[k]);
  const tiles = DEPT_TILES.filter((t): t is typeof t & { key: DeptPage } => t.key !== 'links' && shown(t.key));
  /** 부서에 등록한 기능 가운데 지금 내가 열 수 있는 것: 처음 화면에 바로 타일로 보인다 */
  const links = shown('links')
    ? withOpens(doc, opens)
        .map((k) => props.features.find((f) => f.key === k))
        .filter((f): f is IDeptLinkable => !!f && props.canOpen(f.key))
    : [];

  const title = (icon: string, t: string): React.ReactElement => (
    <div className={styles.groupRow} style={{ marginBottom: 8 }}>
      <button type="button" className={styles.folderBtn} onClick={() => go('home')}>
        ← {dept.name} 처음
      </button>
      <h2 style={{ margin: 0, fontSize: 20 }}>
        {icon} {dept.name} {t}
      </h2>
      <span className={styles.spacer} />
      <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => reload()} title="다른 선생님이 바꾼 내용을 다시 읽습니다">
        🔄 새로 읽기
      </button>
      {msg && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { flexBasis: '100%' } }} onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
    </div>
  );

  return (
    <div>
      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {err}{' '}
          <button type="button" className={styles.linkBtn} onClick={() => reload()}>
            다시 시도
          </button>
        </MessageBar>
      )}
      {broken !== undefined && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline>
          {dept.name} 부서 자료 파일이 깨져 읽을 수 없습니다.{' '}
          {canManage ? (
            <button type="button" className={styles.linkBtn} disabled={busy} onClick={() => restart()}>
              빈 자료로 새로 시작(원래 파일은 보관)
            </button>
          ) : (
            '부서 관리자에게 알려 주세요.'
          )}
        </MessageBar>
      )}
      {!doc && !err && broken === undefined && <Spinner size={SpinnerSize.large} label="부서 자료를 불러오는 중..." />}
      {doc && page === 'home' && (
        <>
          <div className={styles.welcome}>
            <div>
              <h2>
                {dept.icon} {dept.name}
              </h2>
              <p className={styles.muted} style={KW}>
                {doc.intro || `${dept.name} 선생님들만 보는 공간입니다.`}
              </p>
            </div>
            <div className={styles.welcomeBtns}>
              <button type="button" className={styles.folderBtn} onClick={() => reload()} title="다른 선생님이 바꾼 내용을 다시 읽습니다">
                🔄 새로 읽기
              </button>
            </div>
          </div>
          {props.admin && !dept.people.some((p) => !!myMail && lower(p.email) === myMail) && !isDeptManager(dept, myMail) && (
            <MessageBar messageBarType={MessageBarType.info} isMultiline>
              관리자라서 이 부서 공간을 볼 수 있습니다(부서 인원은 아님).
            </MessageBar>
          )}
          <PinnedNotices doc={doc} onMore={() => go('notice')} show={shown('notice')} />
          <div className={styles.roleGrid}>
            {tiles.map((t) => (
              <button key={t.key} type="button" className={styles.roleCard} style={tileVars('#3f6fb5')} onClick={() => go(t.key)}>
                <div className={styles.icon} aria-hidden="true">
                  {t.icon}
                </div>
                <h2>{t.title}</h2>
                <p>{tileSummary(t.key, doc, myMail)}</p>
              </button>
            ))}
            {links.map((f) => (
              <button key={f.key} type="button" className={styles.roleCard} style={tileVars(f.color)} onClick={() => props.onOpenFeature(f.key)}>
                <div className={styles.icon} aria-hidden="true">
                  {f.icon}
                </div>
                <h2>{f.title}</h2>
                {f.desc && <p>{f.desc}</p>}
              </button>
            ))}
            {canManage && (
              <button type="button" className={styles.roleCard} style={tileVars('#4a5668')} onClick={() => go('manage')}>
                <div className={styles.icon} aria-hidden="true">
                  ⚙️
                </div>
                <h2>{dept.name} 관리</h2>
                <div className={styles.who}>부서 관리자</div>
                <p>소개 글·보일 기능·업무 분장 표를 정합니다.</p>
              </button>
            )}
          </div>
          {!tiles.length && !links.length && !canManage && <p className={styles.muted}>아직 이 부서 공간에 보일 기능이 없습니다. 부서 관리자에게 알려 주세요.</p>}
        </>
      )}
      {doc && page === 'notice' && (
        <>
          {title('📢', '공지')}
          <NoticePage doc={doc} canManage={canManage} busy={busy} myName={myName} myMail={myMail} save={save} />
        </>
      )}
      {doc && page === 'duties' && (
        <>
          {title('📋', '업무 분장')}
          <DutiesPage doc={doc} canManage={canManage} busy={busy} myMail={myMail} save={save} />
        </>
      )}
      {doc && page === 'manage' && canManage && (
        <>
          {title('⚙️', '관리')}
          <ManagePage doc={doc} dept={dept} features={props.features} opens={opens} admin={props.admin} busy={busy} save={save} saveOpens={saveOpens} onDirty={setDirtyRef} />
        </>
      )}
      {msg && page === 'home' && (
        <MessageBar messageBarType={msg.ok ? MessageBarType.success : MessageBarType.error} isMultiline styles={{ root: { marginTop: 8 } }}>
          {msg.text}
        </MessageBar>
      )}
      {confirmEl}
    </div>
  );
}

function tileSummary(k: DeptPage, doc: IDeptData, myMail: string): string {
  if (k === 'notice') {
    const n = doc.notices.length;
    return n ? `공지 ${n}개 · 최근: ${sortNotices(doc.notices)[0].title || '(제목 없음)'}` : '아직 공지가 없습니다.';
  }
  const mine = myDutyRow(doc.duties, myMail);
  if (!mine) return doc.duties.length ? `부서 선생님 ${doc.duties.length}명의 업무를 봅니다.` : '아직 업무 분장 표가 없습니다.';
  const st = dutyState(mine);
  return st === 'todo' ? '내 업무를 확인해 주세요.' : st === 'changed' ? '내 업무가 바뀌었습니다. 다시 확인해 주세요.' : st === 'ok' ? '내 업무를 확인했습니다 ✔' : '내 업무가 아직 비어 있습니다.';
}

/** 부서 처음 화면 맨 위: 고정한 공지(글은 자르지 않음) */
function PinnedNotices(p: { doc: IDeptData; show: boolean; onMore: () => void }): React.ReactElement | null {
  if (!p.show) return null;
  const pins = sortNotices(p.doc.notices).filter((n) => n.pin);
  if (!pins.length) return null;
  return (
    <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 8 } }}>
      {pins.slice(0, 3).map((n) => (
        <div key={n.id} style={{ ...KW, marginBottom: 4 }}>
          📌 <b>{n.title || '(제목 없음)'}</b>
          {n.body && <div>{n.body}</div>}
        </div>
      ))}
      <button type="button" className={styles.linkBtn} onClick={p.onMore}>
        공지 모두 보기{pins.length > 3 ? `(고정 공지 ${pins.length}개)` : ''}
      </button>
    </MessageBar>
  );
}

function NoticePage(p: { doc: IDeptData; canManage: boolean; busy: boolean; myName: string; myMail: string; save: Saver }): React.ReactElement {
  const [edit, setEdit] = React.useState<IDeptNotice | undefined>();
  const [ask, confirmEl] = useConfirm();
  const list = sortNotices(p.doc.notices);
  return (
    <div>
      {p.canManage && (
        <div className={styles.groupRow}>
          <PrimaryButton text="＋ 새 공지" disabled={p.busy} onClick={() => setEdit({ id: '', title: '', body: '', by: p.myName, email: p.myMail, at: '' })} />
        </div>
      )}
      {!list.length && <p className={styles.muted}>{p.canManage ? '아직 공지가 없습니다. ‘＋ 새 공지’로 올려 주세요.' : '아직 공지가 없습니다.'}</p>}
      {list.map((n) => (
        <div key={n.id} className={styles.txBox}>
          <div className={styles.groupRow} style={{ margin: 0 }}>
            <b style={{ fontSize: 16, ...KW }}>
              {n.pin ? '📌 ' : ''}
              {n.title || '(제목 없음)'}
            </b>
            <span className={styles.spacer} />
            <span className={styles.muted} style={{ fontSize: 13 }}>
              {n.by} · {n.at ? shortStamp(new Date(n.at)) : ''}
              {n.editedAt ? ' (고침)' : ''}
            </span>
          </div>
          {n.body && <p style={{ ...KW, margin: '6px 0 0' }}>{n.body}</p>}
          {p.canManage && (
            <div className={styles.groupRow} style={{ marginTop: 6 }}>
              <DefaultButton text="고치기" disabled={p.busy} onClick={() => setEdit(n)} />
              <DefaultButton
                text="지우기"
                disabled={p.busy}
                onClick={async () => {
                  if (await ask(`‘${n.title || '(제목 없음)'}’ 공지를 지울까요?`, '지우기')) await p.save((d) => ({ ...d, notices: d.notices.filter((x) => x.id !== n.id) }), '공지를 지웠습니다.');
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
  useCloseGuard(dirty);
  const [ask, confirmEl] = useConfirm();
  const close = async (): Promise<void> => {
    if (dirty && !(await ask('쓰던 공지를 버리고 닫을까요?', '버리기'))) return;
    p.onClose();
  };
  const ok = (title.trim() || body.trim()) && !p.busy;
  // 새 공지 번호는 창을 연 때 한 번만 정한다(다시 시도해도 같은 공지)
  const newId = React.useRef(newRowId());
  const submit = async (): Promise<void> => {
    const now = new Date().toISOString();
    const isNew = !p.init.id;
    const n: IDeptNotice = isNew
      ? { id: newId.current, title: title.trim(), body: body.trim(), pin: pin || undefined, by: p.myName, email: p.myMail, at: now }
      : { ...p.init, title: title.trim(), body: body.trim(), pin: pin || undefined, editedAt: now };
    const done = await p.save(
      (d) => {
        if (isNew) return d.notices.some((x) => x.id === n.id) ? d : { ...d, notices: [n].concat(d.notices) };
        // 그사이 지워진 공지는 다시 살리지 않는다
        if (!d.notices.some((x) => x.id === n.id)) return '그사이 다른 분이 이 공지를 지웠습니다.';
        return { ...d, notices: d.notices.map((x) => (x.id === n.id ? n : x)) };
      },
      isNew ? '공지를 올렸습니다.' : '공지를 고쳤습니다.',
      (d) => d.notices.some((x) => x.id === n.id && x.title === n.title && x.body === n.body && !!x.pin === !!n.pin)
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
      {/* 저장이 끝나면 닫히는 창이라, 저장하는 동안 적은 글이 사라지지 않게 칸을 잠근다(R4B-3) */}
      <TextField label="제목" value={title} disabled={p.busy} maxLength={MAX_TITLE} onChange={(_, v) => setTitle(v || '')} />
      <TextField label="내용" value={body} disabled={p.busy} multiline autoAdjustHeight rows={6} maxLength={MAX_BODY} onChange={(_, v) => setBody(v || '')} />
      <Checkbox label="📌 부서 처음 화면 맨 위에 고정" checked={pin} disabled={p.busy} onChange={(_, v) => setPin(!!v)} styles={{ root: { marginTop: 10 } }} />
      {confirmEl}
    </Sheet>
  );
}

const STATE_TEXT: { [k: string]: string } = { ok: '✔ 확인', changed: '↻ 바뀜(확인 전)', todo: '확인 전', none: '-', noAccount: '계정 없음' };

function DutiesPage(p: { doc: IDeptData; canManage: boolean; busy: boolean; myMail: string; save: Saver }): React.ReactElement {
  const rows = p.doc.duties;
  const mine = myDutyRow(rows, p.myMail);
  const st = mine ? dutyState(mine) : 'none';
  const confirmMine = (): Promise<boolean> => {
    const seen = mine ? mine.work : '';
    return p.save(
      (d) => {
        const r = confirmDuty(d, p.myMail, seen, new Date().toISOString());
        return r.ok ? r.doc : '그사이 내 업무가 바뀌었습니다. 바뀐 업무를 읽고 다시 눌러 주세요.';
      },
      '',
      (d) => {
        const r = myDutyRow(d.duties, p.myMail);
        return !!r && !!r.okAt && r.okWork === seen;
      }
    );
  };
  const c = dutyCounts(rows);
  return (
    <div>
      {mine && st !== 'none' && (
        <MessageBar messageBarType={st === 'ok' ? MessageBarType.success : MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }}>
          <b>내 업무</b>
          <div style={{ ...KW, margin: '4px 0' }}>{mine.work}</div>
          {st === 'ok' ? (
            <span>✔ {mine.okAt ? shortStamp(new Date(mine.okAt)) : ''}에 확인했습니다.</span>
          ) : (
            <PrimaryButton text={st === 'changed' ? '바뀐 업무 확인했습니다' : '내 업무 확인했습니다'} disabled={p.busy} onClick={() => confirmMine()} />
          )}
        </MessageBar>
      )}
      {!rows.length && <p className={styles.muted}>{p.canManage ? '아직 업무 분장 표가 없습니다. ⚙️ 부서 관리 › 업무 분장 표에서 만듭니다.' : '아직 업무 분장 표가 없습니다.'}</p>}
      {rows.length > 0 && (
        <>
          <p className={styles.muted} style={{ margin: '0 0 6px' }}>
            업무가 적힌 선생님 {c.need}명 중 {c.ok}명 확인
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
                {rows.map((r) => (
                  <tr key={r.id} style={mine && r.id === mine.id ? { fontWeight: 600 } : undefined}>
                    <td style={{ whiteSpace: 'nowrap' }}>
                      {r.name}
                      {mine && r.id === mine.id ? ' (나)' : ''}
                    </td>
                    <td style={{ ...KW, minWidth: 160 }}>{r.work || <span className={styles.muted}>(비어 있음)</span>}</td>
                    <td style={{ whiteSpace: 'nowrap' }}>{STATE_TEXT[dutyState(r)]}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </>
      )}
    </div>
  );
}

const shownKeys = (h: { [k: string]: boolean } | undefined): string[] =>
  Object.keys(h || {})
    .filter((k) => !!(h as { [k: string]: boolean })[k])
    .sort();
/** 기능 타일마다 숨겼는지(적히지 않은 칸은 보임) */
const hiddenAll = (h: { [k: string]: boolean } | undefined): { [k: string]: boolean } => {
  const out: { [k: string]: boolean } = {};
  DEPT_TILES.forEach((t) => (out[t.key] = !!(h && h[t.key])));
  return out;
};
/** 고른 기능: 내가 고르고 뺀 것만 지금 목록에 얹는다(다른 분이 바꾸지 않았으면 내 목록 그대로) */
const followLinks = (mine: string[], was: string[], now: string[]): string[] =>
  same(was, now) ? mine : now.filter((k) => was.indexOf(k) < 0 || mine.indexOf(k) >= 0).concat(mine.filter((k) => was.indexOf(k) < 0 && now.indexOf(k) < 0));
const rowSig = (rows: IDutyRow[]): string => JSON.stringify(rows.map((r) => [r.id, r.name, r.email, r.work]));

/** 체크해도 부서 선생님 모두에게 열리지는 않는 기능에 붙이는 말 */
function linkNote(f: IDeptLinkable, admin: boolean, opens: string[]): string {
  if (!admin && opens.indexOf(f.key) >= 0) return '학교 관리자가 정함';
  if (f.mode === 'admin') return '지금은 관리자만';
  if (f.mode !== 'managers') return '';
  return DEPT_OPENABLE.indexOf(f.key) < 0 ? '담당자에게만 보임' : admin ? '' : '학교 관리자가 정함';
}

function ManagePage(p: {
  doc: IDeptData;
  dept: IDeptSpace;
  features: IDeptLinkable[];
  /** 이 부서 선생님께 열어 둔 담당자용 기능 */
  opens: string[];
  /** 학교 관리자(담당자용 기능을 부서에 여는 것은 학교 관리자만) */
  admin: boolean;
  busy: boolean;
  save: Saver;
  /** mine = 담당자용 기능의 체크를 이 화면에서 바꿨는가 */
  saveOpens: (next: string[], mine: boolean) => Promise<OpensSaved>;
  onDirty: (d: boolean) => void;
}): React.ReactElement {
  const { doc, dept } = p;
  const nowLinks = withOpens(doc, p.opens);
  const [intro, setIntro] = React.useState(doc.intro || '');
  const [hidden, setHidden] = React.useState<{ [k: string]: boolean }>(hiddenAll(doc.hidden));
  const [links, setLinks] = React.useState<string[]>(nowLinks);
  // 저장하면 다른 부서 관리자가 그사이 바꾼 처음 화면 설정도 함께 온다: 내가 손대지 않은 칸은 그 값으로(R4F-1)
  const screen = { intro: doc.intro || '', hidden: hiddenAll(doc.hidden), links: nowLinks };
  useFollow(screen, (was, now) => {
    setIntro((x) => follow(x, was.intro, now.intro));
    setHidden((x) => followKeys(x, was.hidden, now.hidden));
    setLinks((x) => followLinks(x, was.links, now.links));
  });
  const [rows, setRows] = React.useState<IDutyRow[]>(doc.duties);
  // 화면을 연 때의 표(저장 때 내가 바꾼 줄만 골라 얹으려고)
  const startRows = React.useRef<IDutyRow[]>(doc.duties);
  const markSaved = (saved: IDutyRow[]): void => {
    startRows.current = saved;
    setRows(saved);
  };
  const [rowErr, setRowErr] = React.useState<string | undefined>();
  const [ask, confirmEl] = useConfirm();
  const rowsDirty = rowSig(rows) !== rowSig(startRows.current);
  const setDirty =
    intro.trim() !== (doc.intro || '') || JSON.stringify(shownKeys(hidden)) !== JSON.stringify(shownKeys(doc.hidden)) || JSON.stringify(links) !== JSON.stringify(nowLinks);
  /** 담당자용 기능과 나머지 가운데 한쪽만 저장됐을 때 알릴 말 */
  const [half, setHalf] = React.useState('');
  /** 체크는 돼 있지만 아직 부서 선생님께 열리지 않은 담당자용 기능(부서 관리자가 예전에 체크한 것 등) */
  const pending = p.admin ? p.features.filter((f) => opensHere(f) && links.indexOf(f.key) >= 0 && nowLinks.indexOf(f.key) >= 0 && p.opens.indexOf(f.key) < 0) : [];
  useCloseGuard(rowsDirty || setDirty);
  React.useEffect(() => {
    p.onDirty(rowsDirty || setDirty);
  }, [rowsDirty, setDirty]);
  React.useEffect(
    () => () => {
      p.onDirty(false);
    },
    []
  );
  // 저장한 뒤(또는 표를 고치지 않은 동안) 새 파일 내용으로 표를 맞춘다
  React.useEffect(() => {
    if (rowSig(rows) !== rowSig(startRows.current)) return;
    if (rows === doc.duties) return;
    startRows.current = doc.duties;
    setRows(doc.duties);
  }, [doc.duties, rows]);

  const saveScreen = async (): Promise<void> => {
    const text = intro.trim().slice(0, 1000);
    let opened: OpensSaved = 'same';
    setHalf('');
    if (p.admin) {
      // 지금 닫아 둔 기능('관리자만')을 열어 둔 것은 체크를 빼지 않았으면 그대로 둔다
      const next = DEPT_OPENABLE.filter((k) => links.indexOf(k) >= 0 && (p.opens.indexOf(k) >= 0 || p.features.some((f) => f.key === k && opensHere(f))));
      const mine = DEPT_OPENABLE.some((k) => (links.indexOf(k) >= 0) !== (nowLinks.indexOf(k) >= 0));
      const differ = JSON.stringify(next) !== JSON.stringify(p.opens);
      if (mine || differ) opened = await p.saveOpens(next, mine);
      if (opened === 'fail') return;
    }
    const ok = await p.save(
      (d) => {
        // 내가 바꾼 칸만 최신 파일에 얹는다(다른 부서 관리자가 그사이 바꾼 칸을 되돌리지 않게, R4F-1)
        const n: IDeptData = { ...d, links: followLinks(links, screen.links, d.links || []) };
        const nextIntro = text !== screen.intro ? text : d.intro;
        if (nextIntro) n.intro = nextIntro;
        else delete n.intro;
        const h: { [k: string]: boolean } = {};
        shownKeys(followKeys(hidden, screen.hidden, hiddenAll(d.hidden))).forEach((k) => (h[k] = true));
        if (Object.keys(h).length) n.hidden = h;
        else delete n.hidden;
        return n;
      },
      '부서 처음 화면 설정을 저장했습니다.'
    );
    if (opened === 'stale') setHalf('다른 관리자가 그사이 이 부서에 연 기능을 바꿔서 담당자용 기능은 열지 않았습니다. 앱을 새로 고친 뒤 다시 저장해 주세요.');
    else if (!ok && opened === 'saved') setHalf('담당자용 기능을 부서에 열고 닫은 것은 이미 저장됐습니다. 소개 글 같은 나머지는 저장하지 못했습니다.');
  };
  const saveRows = async (): Promise<void> => {
    if (rows.some((r) => !r.name.trim())) {
      setRowErr('이름이 빈 줄이 있습니다. 이름을 적거나 줄을 지워 주세요.');
      return;
    }
    setRowErr(undefined);
    const mine = rows.map((r) => ({ ...r, name: r.name.trim(), work: r.work.trim().slice(0, MAX_WORK) }));
    const start = startRows.current;
    const startSig: { [id: string]: string } = {};
    start.forEach((r) => (startSig[r.id] = `${r.name}\n${r.work}`));
    // 내가 고친 줄이 저장 뒤에도 그대로인지(그사이 선생님 '확인' 저장에 덮이지 않았는지)
    const changed = mine.filter((r) => startSig[r.id] !== `${r.name}\n${r.work}`);
    const ok = await p.save(
      (d) => ({ ...d, duties: mergeDutyRows(d.duties, start, mine) }),
      '업무 분장 표를 저장했습니다.',
      (d) => changed.every((r) => d.duties.some((x) => (x.id === r.id || (!!r.email && lower(x.email) === lower(r.email))) && x.work === r.work))
    );
    if (ok) {
      // 저장한 표를 기준으로(곧 새 파일 내용으로 맞춰짐)
      markSaved(mine);
    }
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
        <b>🔗 자주 쓰는 기능</b>
        <span className={styles.muted}> — 체크한 기능은 부서 공간 처음 화면에 바로 보이고, 이 부서 선생님 모두가 눌러서 엽니다.</span>
        {hidden.links && <div className={styles.muted}>지금은 위 ‘보일 기능’에서 꺼 두어 보이지 않습니다.</div>}
      </div>
      <div className={styles.todayPick}>
        {p.features.map((f) => (
          <label key={f.key} className={styles.todayPickItem}>
            <input type="checkbox" checked={links.indexOf(f.key) >= 0} disabled={!p.admin && (opensHere(f) || p.opens.indexOf(f.key) >= 0)} onChange={() => setLinks(links.indexOf(f.key) >= 0 ? links.filter((k) => k !== f.key) : links.concat(f.key))} /> {f.icon} {f.title}
            {linkNote(f, p.admin, p.opens) && <span className={styles.muted}> ({linkNote(f, p.admin, p.opens)})</span>}
          </label>
        ))}
      </div>
      {half && (
        <p className={styles.muted} style={{ ...KW, margin: '6px 0 0' }}>
          {half}
        </p>
      )}
      {pending.length > 0 && !half && (
        <p className={styles.muted} style={{ ...KW, margin: '6px 0 0' }}>
          {pending.map((f) => f.title).join(', ')}: 체크만 돼 있고 아직 부서 선생님께 열리지 않았습니다. 아래 저장을 누르면 열립니다.
        </p>
      )}
      <div className={styles.groupRow} style={{ marginTop: 8 }}>
        <span className={styles.spacer} />
        {setDirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        <PrimaryButton text="처음 화면 설정 저장" disabled={p.busy || (!setDirty && !pending.length)} onClick={() => saveScreen().catch(() => undefined)} />
      </div>

      <h3 className={styles.mySetHead}>📋 업무 분장 표</h3>
      <p className={styles.muted} style={{ ...KW, marginTop: 0 }}>
        선생님마다 맡은 업무를 적습니다. 업무 글을 바꾸면 그 선생님은 다시 ‘확인’을 눌러야 합니다.
      </p>
      {missing.length > 0 && (
        <MessageBar messageBarType={MessageBarType.info} isMultiline styles={{ root: { marginBottom: 6 } }}>
          <span style={KW}>부서 인원 중 표에 없는 분: {missing.map((x) => x.name).join(', ')}</span>{' '}
          <button type="button" className={styles.linkBtn} disabled={p.busy} onClick={() => setRows(syncDutyRows(rows, dept.people))}>
            표에 더하기
          </button>
        </MessageBar>
      )}
      {left.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 6 } }}>
          <span style={KW}>지금 부서 인원이 아닌 분: {left.map((x) => x.name).join(', ')} — 떠나셨으면 줄을 지워 주세요.</span>
        </MessageBar>
      )}
      {rows.map((r, i) => (
        <div key={r.id} className={styles.txBox} style={{ display: 'flex', gap: 8, alignItems: 'flex-start', flexWrap: 'wrap', marginTop: 8 }}>
          {r.email ? (
            <b style={{ minWidth: 90, paddingTop: 6 }}>{r.name}</b>
          ) : (
            <TextField
              ariaLabel="선생님 이름"
              placeholder="선생님 이름"
              description="계정 없음(확인 못 함)"
              value={r.name}
              disabled={p.busy}
              onChange={(_, v) => setRows(rows.map((x, j) => (j === i ? { ...x, name: v || '' } : x)))}
              styles={{ root: { width: 140 } }}
            />
          )}
          <TextField
            ariaLabel={`${r.name} 맡은 업무`}
            placeholder="맡은 업무(여러 줄 가능)"
            value={r.work}
            multiline
            autoAdjustHeight
            rows={2}
            maxLength={MAX_WORK}
            disabled={p.busy}
            onChange={(_, v) => setRows(rows.map((x, j) => (j === i ? { ...x, work: v || '' } : x)))}
            styles={{ root: { flex: 1, minWidth: 160 } }}
          />
          <button
            type="button"
            className={styles.ceBtn}
            title="줄 지우기"
            disabled={p.busy}
            aria-label={`${r.name} 줄 지우기`}
            onClick={async () => {
              if (await ask(`${r.name || '(이름 없음)'} 선생님 줄을 지울까요?`, '지우기')) setRows(rows.filter((_, j) => j !== i));
            }}
          >
            🗑
          </button>
        </div>
      ))}
      <p className={styles.muted} style={{ ...KW, margin: '6px 0 0', fontSize: 13 }}>
        부서 인원은 ‘표에 더하기’로 넣습니다. 부서 밖 분(예: 겸임)은 이름만 적어 넣을 수 있지만 계정이 없어 그분이 직접 ‘확인’을 누를 수는 없습니다.
      </p>
      {rowErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 6 } }}>
          {rowErr}
        </MessageBar>
      )}
      <div className={styles.groupRow} style={{ marginTop: 8 }}>
        <DefaultButton text="＋ 이름 적어서 줄 더하기" disabled={p.busy} onClick={() => setRows(rows.concat({ id: newRowId(), name: '', work: '' }))} />
        <span className={styles.spacer} />
        {rowsDirty && <span className={styles.muted}>저장하지 않은 변경이 있습니다.</span>}
        <PrimaryButton text="업무 분장 표 저장" disabled={p.busy || !rowsDirty} onClick={() => saveRows()} />
      </div>

      <h3 className={styles.mySetHead}>🗓️ 새 학년도 정리</h3>
      <div className={styles.groupRow}>
        <DefaultButton
          text="업무 확인 모두 다시 받기"
          disabled={p.busy || rowsDirty || !doc.duties.some((r) => r.okAt)}
          title={rowsDirty ? '업무 분장 표를 먼저 저장해 주세요' : undefined}
          onClick={async () => {
            if (await ask('모든 선생님의 ‘확인’ 표시를 지울까요? 선생님들은 업무를 다시 확인해야 합니다.', '다시 받기'))
              await p.save(resetConfirms, '업무 확인 표시를 모두 지웠습니다. 선생님들께 다시 확인해 달라고 알려 주세요.', (d) => d.duties.every((r) => !r.okAt));
          }}
        />
        <DefaultButton
          text="고정 안 한 지난 공지 지우기"
          disabled={p.busy || !doc.notices.some((n) => !n.pin)}
          onClick={async () => {
            const before = isoDate();
            if (await ask('오늘보다 앞에 올린 공지 중 고정하지 않은 것을 모두 지울까요? 되돌릴 수 없습니다.', '지우기')) await p.save((d) => clearOldNotices(d, before), '지난 공지를 지웠습니다.');
          }}
        />
      </div>

      <h3 className={styles.mySetHead}>👥 부서 인원·부서 관리자</h3>
      <p style={{ ...KW, margin: '0 0 4px' }}>
        부서 인원 {dept.people.length}명: {dept.people.length ? dept.people.map((x) => x.name).join(', ') : <span className={styles.muted}>없음</span>}
      </p>
      <p style={{ ...KW, margin: '0 0 4px' }}>
        부서 관리자: {dept.managers.length ? dept.managers.map((x) => x.name).join(', ') : <span className={styles.muted}>없음(학교 관리자만)</span>}
      </p>
      <p className={styles.muted} style={{ margin: 0 }}>
        부서 인원과 부서 관리자는 학교 관리자가 ⚙️ 관리 › 부서 공간에서 바꿉니다.
      </p>
      {confirmEl}
    </div>
  );
}

/** 시험에서 따로 그려 보는 부분 */
export const DeptSpaceParts = { ManagePage };
