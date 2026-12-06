import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dialog,
  DialogFooter,
  DialogType,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  ProgressIndicator,
  SearchBox,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { DEFAULT_CONFIG, IAppConfig, IAppData } from '../services/config';
import { Graph, IChatAttachment, isStatus } from '../services/graph';
import { shortName } from '../services/classify';
import {
  IGroup,
  ISavedGroup,
  ITeacher,
  attachmentId,
  byDepartment,
  loadSavedGroups,
  messageHtml,
  personalize,
  loadTeacherList, teacherSource,
  quickGroups,
  searchTeachers,
  storeSavedGroups
} from '../services/teachers';
import { Guide } from './Guide';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

type Status = { state: 'wait' | 'sending' | 'ok' | 'fail'; error?: string };

const CHAT_FOLDER = 'Microsoft Teams 채팅 파일';

function fmtSize(n: number): string {
  return n < 1024 * 1024 ? `${Math.max(1, Math.round(n / 1024))}KB` : `${(n / 1024 / 1024).toFixed(1)}MB`;
}

export function SendChatView(props: IProps): React.ReactElement {
  const { data, graph } = props;
  const myId = data.me.id;
  const [teachers, setTeachers] = React.useState<ITeacher[] | undefined>();
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [selected, setSelected] = React.useState<string[]>([]);
  const [query, setQuery] = React.useState('');
  const [open, setOpen] = React.useState<{ [dept: string]: boolean }>({});
  const [saved, setSaved] = React.useState<ISavedGroup[]>(() => loadSavedGroups(myId));
  const [saveName, setSaveName] = React.useState<string | undefined>();

  const [text, setText] = React.useState('');
  const [files, setFiles] = React.useState<File[]>([]);
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const textRef = React.useRef<HTMLTextAreaElement | null>(null);

  const [status, setStatus] = React.useState<{ [id: string]: Status }>({});
  const [phase, setPhase] = React.useState<'edit' | 'sending' | 'done'>('edit');
  const [stepText, setStepText] = React.useState('');
  const [sendErr, setSendErr] = React.useState<string | undefined>();
  const uploaded = React.useRef<{ key: string; att: IChatAttachment[] } | undefined>();
  const [ask, confirmEl] = useConfirm();

  const load = React.useCallback(() => {
    setLoadErr(undefined);
    setTeachers(undefined);
    const upn = data.me.userPrincipalName || data.me.mail || '';
    loadTeacherList(graph, teacherSource(props.config, data.settings, DEFAULT_CONFIG.teacherGroupMail), upn)
    .then(setTeachers)
      .catch((e) =>
        setLoadErr(
          isStatus(e, 403)
            ? `선생님 목록을 읽을 권한이 없습니다. 관리자가 앱 권한(User.Read.All, GroupMember.Read.All)을 승인했는지 확인해 주세요.`
            : (e as Error).message
        )
      );
  }, [graph, data.me, props.config.teacherGroupMail, data.settings.teacherSource]);
  React.useEffect(load, [load]);

  if (loadErr)
    return (
      <MessageBar messageBarType={MessageBarType.error} isMultiline>
        {loadErr} <Link onClick={load}>다시 시도</Link>
      </MessageBar>
    );
  if (!teachers) return <Spinner size={SpinnerSize.large} label="선생님 목록을 불러오는 중..." />;

  const byId: { [id: string]: ITeacher } = {};
  teachers.forEach((t) => (byId[t.id] = t));
  const groups = quickGroups(teachers, data.homerooms);
  const depts = byDepartment(teachers);
  const busy = phase === 'sending';
  const sel = selected.filter((id) => byId[id] && id !== myId);
  const isSel = (id: string): boolean => selected.indexOf(id) >= 0;

  const toggle = (id: string, on?: boolean): void => {
    if (id === myId || busy) return;
    setSelected((s) => {
      const has = s.indexOf(id) >= 0;
      const want = on === undefined ? !has : on;
      if (want && !has) return s.concat(id);
      if (!want && has) return s.filter((x) => x !== id);
      return s;
    });
  };
  const setMany = (ids: string[], on: boolean): void => {
    if (busy) return;
    const list = ids.filter((id) => id !== myId);
    setSelected((s) => (on ? s.concat(list.filter((id) => s.indexOf(id) < 0)) : s.filter((x) => list.indexOf(x) < 0)));
  };
  const allIn = (ids: string[]): boolean => {
    const l = ids.filter((id) => id !== myId);
    return l.length > 0 && l.every(isSel);
  };
  const someIn = (ids: string[]): boolean => ids.some(isSel);

  const groupChip = (g: IGroup | (ISavedGroup & { key: string; icon: string; label: string }), onRemove?: () => void): React.ReactElement => {
    const ids = g.ids.filter((id) => byId[id] && id !== myId);
    const on = allIn(ids);
    return (
      <span key={g.key} className={`${styles.groupChip} ${on ? styles.groupOn : ''}`}>
        <button type="button" disabled={busy || !ids.length} onClick={() => setMany(ids, !on)} title={on ? '이 묶음 빼기' : '이 묶음 모두 고르기'}>
          {g.icon} {g.label} <b>{ids.length}</b>
        </button>
        {onRemove && (
          <button type="button" className={styles.groupX} onClick={onRemove} title="저장한 묶음 지우기" aria-label="저장한 묶음 지우기">
            ✕
          </button>
        )}
      </span>
    );
  };

  const teacherRow = (t: ITeacher, showDept?: boolean): React.ReactElement => {
    const me = t.id === myId;
    return (
      <label key={t.id} className={`${styles.tRow} ${isSel(t.id) ? styles.tOn : ''} ${me ? styles.tMe : ''}`}>
        <Checkbox checked={isSel(t.id)} disabled={me || busy} onChange={(_, c) => toggle(t.id, !!c)} />
        <span className={styles.tName}>
          {t.name}
          {me && <span className={styles.muted}> (나)</span>}
        </span>
        <span className={styles.tMeta}>{[showDept ? t.dept : '', t.title].filter(Boolean).join(' · ')}</span>
      </label>
    );
  };

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list) return;
    const arr = Array.prototype.slice.call(list) as File[];
    setFiles((f) => f.concat(arr.filter((x) => !f.some((y) => y.name === x.name && y.size === x.size))));
    uploaded.current = undefined;
  };

  const insertName = (): void => {
    const el = textRef.current;
    const pos = el ? el.selectionStart : text.length;
    setText(text.slice(0, pos) + '{이름}' + text.slice(pos));
  };

  const saveGroup = (): void => {
    const name = (saveName || '').trim();
    if (!name || !sel.length) return;
    const next = saved.filter((g) => g.name !== name).concat({ name, ids: sel });
    setSaved(next);
    storeSavedGroups(myId, next);
    setSaveName(undefined);
  };
  const removeSaved = async (name: string): Promise<void> => {
    if (!(await ask(`저장한 묶음 '${name}'을(를) 지울까요?`, '지우기'))) return;
    const next = saved.filter((g) => g.name !== name);
    setSaved(next);
    storeSavedGroups(myId, next);
  };

  /** 첨부 파일을 내 OneDrive에 올리고 받는 분들께 공유 */
  const prepareFiles = async (targets: ITeacher[]): Promise<IChatAttachment[]> => {
    if (!files.length) return [];
    const key = files.map((f) => `${f.name}|${f.size}`).join('/');
    const driveId = await graph.myDriveId();
    let att: IChatAttachment[];
    let items: { id: string }[];
    if (uploaded.current && uploaded.current.key === key) {
      att = uploaded.current.att;
      items = att.map((a) => ({ id: (a as IChatAttachment & { itemId: string }).itemId }));
    } else {
      att = [];
      items = [];
      for (let i = 0; i < files.length; i++) {
        const f = files[i];
        setStepText(`파일 올리는 중 (${i + 1}/${files.length}) ${f.name}`);
        const item = await graph.upload(driveId, `${CHAT_FOLDER}/${f.name}`, await f.arrayBuffer(), 'rename');
        const id = attachmentId(item.eTag);
        if (!id) throw new Error(`${f.name}: 첨부 정보를 만들지 못했습니다.`);
        att.push({ id, url: item.webUrl, name: item.name, itemId: item.id } as IChatAttachment);
        items.push({ id: item.id });
      }
      uploaded.current = { key, att };
    }
    setStepText('받는 선생님들께 파일 공유하는 중...');
    for (const it of items) await graph.shareWith(driveId, it.id, targets.map((t) => t.email));
    return att.map((a) => ({ id: a.id, url: a.url, name: a.name }));
  };

  const send = async (ids: string[]): Promise<void> => {
    const targets = ids.map((id) => byId[id]).filter((t) => t && t.id !== myId);
    if (!targets.length || !text.trim()) return;
    const ok = await ask(
      `${targets.length}명의 선생님께 각각 1:1 채팅으로 보냅니다.${files.length ? ` 파일 ${files.length}개를 함께 보냅니다.` : ''} 보낸 채팅은 되돌릴 수 없습니다.`,
      `${targets.length}명에게 보내기`
    );
    if (!ok) return;
    setPhase('sending');
    setSendErr(undefined);
    setStatus((s) => {
      const n = { ...s };
      targets.forEach((t) => (n[t.id] = { state: 'wait' }));
      return n;
    });
    let att: IChatAttachment[] = [];
    try {
      att = await prepareFiles(targets);
    } catch (e) {
      setSendErr(`파일을 올리지 못해 보내지 않았습니다: ${(e as Error).message}`);
      setPhase('edit');
      setStatus({});
      return;
    }
    let okCount = 0;
    for (let i = 0; i < targets.length; i++) {
      const t = targets[i];
      setStepText(`보내는 중 (${i + 1}/${targets.length}) ${t.name} 선생님`);
      setStatus((s) => ({ ...s, [t.id]: { state: 'sending' } }));
      try {
        await graph.sendOneOnOne(myId, t.id, messageHtml(personalize(text.trim(), t)), att);
        okCount++;
        setStatus((s) => ({ ...s, [t.id]: { state: 'ok' } }));
      } catch (e) {
        setStatus((s) => ({ ...s, [t.id]: { state: 'fail', error: (e as Error).message } }));
      }
    }
    audit('chat', '채팅 보냄', okCount, text.trim().slice(0, 40));
    setStepText('');
    setPhase('done');
  };

  const sentIds = Object.keys(status);
  const okIds = sentIds.filter((id) => status[id].state === 'ok');
  const failIds = sentIds.filter((id) => status[id].state === 'fail');
  const doneCount = okIds.length + failIds.length;

  const reset = (): void => {
    setPhase('edit');
    setStatus({});
    setText('');
    setFiles([]);
    uploaded.current = undefined;
  };

  const preview = sel.length ? byId[sel[0]] : undefined;
  const q = query.trim();
  const found = q ? searchTeachers(teachers, q) : [];

  return (
    <div>
      <h2 className={styles.sectionTitle}>💬 선생님께 채팅 보내기</h2>
      <Guide title="이렇게 쓰세요">
        <ul>
          <li>왼쪽에서 받는 선생님을 고르세요. 담임·부장 묶음이나 부서 이름 옆 체크박스로 한꺼번에 고를 수 있습니다.</li>
          <li>
            오른쪽에 메시지를 쓰고 필요하면 파일을 붙입니다. <b>{'{이름}'}</b>을 넣으면 받는 선생님 이름으로 바뀝니다(예: {'{이름}'} 선생님 →
            홍길동 선생님).
          </li>
          <li>보내기를 누르면 선생님마다 따로 1:1 채팅이 갑니다. 단체방은 생기지 않고 답장도 각자 1:1로 옵니다.</li>
          <li>파일은 선생님 OneDrive의 &apos;{CHAT_FOLDER}&apos; 폴더에 올라가고, 받는 선생님만 열 수 있게 공유됩니다.</li>
        </ul>
      </Guide>

      <div className={styles.chatSplit}>
        {/* ---------------- 받는 사람 ---------------- */}
        <div className={styles.pickPanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>1</span> 받는 선생님 고르기
          </div>
          {(() => {
            const everyone = teachers.map((t) => t.id).filter((id) => id !== myId);
            const all = allIn(everyone);
            return (
              <div className={styles.groupRow}>
                <Checkbox
                  label={`전체 선생님 모두 고르기 (${everyone.length}명)`}
                  checked={all}
                  indeterminate={!all && someIn(everyone)}
                  disabled={busy || everyone.length === 0}
                  onChange={(_, c) => setMany(everyone, !!c)}
                />
              </div>
            );
          })()}
          <div className={styles.groupRow}>{groups.map((g) => groupChip(g))}</div>
          {saved.length > 0 && (
            <div className={styles.groupRow}>
              <span className={styles.muted}>저장한 묶음</span>
              {saved.map((g) => groupChip({ ...g, key: `s:${g.name}`, icon: '📌', label: g.name }, () => removeSaved(g.name)))}
            </div>
          )}
          <SearchBox placeholder="이름·부서·직함으로 찾기" value={query} onChange={(_, v) => setQuery(v || '')} className={styles.pickSearch} />

          {q ? (
            <div className={styles.tList}>
              {found.length === 0 && <p className={styles.muted}>찾는 선생님이 없습니다.</p>}
              {found.map((t) => teacherRow(t, true))}
            </div>
          ) : (
            <div className={styles.deptList}>
              {depts.map((d) => {
                const ids = d.teachers.map((t) => t.id);
                const all = allIn(ids);
                const isOpen = !!open[d.dept];
                const n = ids.filter(isSel).length;
                return (
                  <div key={d.dept} className={styles.dept}>
                    <div className={styles.deptHead}>
                      <Checkbox
                        checked={all}
                        indeterminate={!all && someIn(ids)}
                        disabled={busy}
                        onChange={(_, c) => setMany(ids, !!c)}
                        ariaLabel={`${d.dept} 모두 고르기`}
                      />
                      <button type="button" className={styles.deptName} onClick={() => setOpen({ ...open, [d.dept]: !isOpen })}>
                        <span>{d.dept}</span>
                        <span className={styles.muted}>
                          {n ? `${n}/` : ''}
                          {ids.length}명
                        </span>
                        <span className={styles.deptArrow}>{isOpen ? '▾' : '▸'}</span>
                      </button>
                    </div>
                    {isOpen && <div className={styles.tList}>{d.teachers.map((t) => teacherRow(t))}</div>}
                  </div>
                );
              })}
            </div>
          )}
        </div>

        {/* ---------------- 내용 ---------------- */}
        <div className={styles.composePanel}>
          <div className={styles.panelTitle}>
            <span className={styles.badge}>2</span> 받는 사람 <b>{sel.length}명</b>
            <span className={styles.spacer} />
            {sel.length > 0 && phase === 'edit' && (
              <>
                <Link onClick={() => setSaveName('')}>📌 묶음으로 저장</Link>
                <Link onClick={() => setSelected([])}>모두 비우기</Link>
              </>
            )}
          </div>
          {sel.length === 0 ? (
            <p className={styles.muted}>왼쪽에서 선생님을 골라 주세요.</p>
          ) : (
            <div className={styles.selChips}>
              {sel.map((id) => {
                const st = status[id];
                return (
                  <span key={id} className={`${styles.selChip} ${st ? styles[`st_${st.state}`] : ''}`} title={st?.error || byId[id].dept}>
                    {st?.state === 'ok' ? '✅ ' : st?.state === 'fail' ? '❌ ' : st?.state === 'sending' ? '⏳ ' : ''}
                    {byId[id].name}
                    {phase === 'edit' && (
                      <button type="button" onClick={() => toggle(id, false)} aria-label={`${byId[id].name} 빼기`}>
                        ✕
                      </button>
                    )}
                  </span>
                );
              })}
            </div>
          )}

          <div className={styles.panelTitle} style={{ marginTop: 14 }}>
            <span className={styles.badge}>3</span> 보낼 내용
          </div>
          <TextField
            multiline
            rows={6}
            autoAdjustHeight
            placeholder={'예: {이름} 선생님, 내일 협의회 자료 보내 드립니다. 미리 읽어 봐 주세요.'}
            value={text}
            onChange={(_, v) => setText(v || '')}
            disabled={phase !== 'edit'}
            componentRef={(c) => {
              const el = c as unknown as { _textElement?: { current: HTMLTextAreaElement | null } } | null;
              textRef.current = (el && el._textElement && el._textElement.current) || null;
            }}
          />
          <div className={styles.composeTools}>
            <DefaultButton text="＋ {이름} 넣기" onClick={insertName} disabled={phase !== 'edit'} />
            <span className={styles.muted}>받는 선생님 이름으로 바뀝니다.</span>
          </div>

          <div
            className={`${styles.drop} ${styles.dropSmall} ${dragOver ? styles.active : ''}`}
            role="button"
            tabIndex={0}
            onClick={() => phase === 'edit' && inputRef.current?.click()}
            onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && phase === 'edit' && inputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              if (phase === 'edit') addFiles(e.dataTransfer.files);
            }}
          >
            📎 파일을 끌어다 놓거나 눌러서 고르세요 (선택)
            <input
              ref={inputRef}
              type="file"
              multiple
              hidden
              onChange={(e) => {
                const list = e.target.files ? (Array.prototype.slice.call(e.target.files) as File[]) : [];
                e.target.value = '';
                addFiles(list);
              }}
            />
          </div>
          {files.length > 0 && (
            <div className={styles.fileChips}>
              {files.map((f) => (
                <span key={`${f.name}|${f.size}`} className={styles.selChip}>
                  📄 {f.name} <span className={styles.muted}>{fmtSize(f.size)}</span>
                  {phase === 'edit' && (
                    <button
                      type="button"
                      onClick={() => {
                        setFiles(files.filter((x) => x !== f));
                        uploaded.current = undefined;
                      }}
                      aria-label={`${f.name} 빼기`}
                    >
                      ✕
                    </button>
                  )}
                </span>
              ))}
            </div>
          )}

          {preview && text.trim() && (
            <>
              <div className={styles.muted} style={{ marginTop: 12 }}>
                미리보기 ({preview.name} 선생님이 받는 모습)
              </div>
              <div className={styles.chatBubble}>
                <div className={styles.chatFrom}>
                  <span className={styles.avatar}>{shortName(data.me.displayName).slice(0, 1)}</span>
                  {shortName(data.me.displayName)} → {preview.name}
                </div>
                <div dangerouslySetInnerHTML={{ __html: messageHtml(personalize(text.trim(), preview)) }} />
                {files.map((f) => (
                  <div key={f.name} className={styles.attPreview}>
                    📄 {f.name}
                  </div>
                ))}
              </div>
            </>
          )}

          {sendErr && (
            <MessageBar messageBarType={MessageBarType.error} isMultiline styles={{ root: { marginTop: 10 } }}>
              {sendErr}
            </MessageBar>
          )}

          {phase === 'sending' && (
            <ProgressIndicator
              label={stepText || '준비 중...'}
              percentComplete={sentIds.length ? doneCount / sentIds.length : undefined}
              styles={{ root: { marginTop: 12 } }}
            />
          )}

          {phase === 'done' && (
            <MessageBar
              messageBarType={failIds.length ? MessageBarType.warning : MessageBarType.success}
              isMultiline
              styles={{ root: { marginTop: 12 } }}
            >
              {okIds.length}명에게 보냈습니다.
              {failIds.length > 0 && (
                <>
                  {' '}
                  {failIds.length}명은 보내지 못했습니다: {failIds.map((id) => `${byId[id].name}(${status[id].error})`).join(', ')}
                </>
              )}
            </MessageBar>
          )}

          <div className={styles.composeSend}>
            {phase === 'edit' && (
              <PrimaryButton
                iconProps={{ iconName: 'Send' }}
                text={sel.length ? `${sel.length}명에게 보내기` : '보내기'}
                disabled={!sel.length || !text.trim()}
                onClick={() => send(sel)}
              />
            )}
            {phase === 'done' && failIds.length > 0 && (
              <PrimaryButton iconProps={{ iconName: 'Refresh' }} text={`실패한 ${failIds.length}명에게 다시 보내기`} onClick={() => send(failIds)} />
            )}
            {phase === 'done' && <DefaultButton text="새 메시지 쓰기" onClick={reset} />}
          </div>
        </div>
      </div>

      <Dialog
        hidden={saveName === undefined}
        onDismiss={() => setSaveName(undefined)}
        dialogContentProps={{ type: DialogType.normal, title: '받는 사람 묶음 저장', subText: `지금 고른 ${sel.length}명을 묶음으로 저장합니다. 이 브라우저에만 저장됩니다.` }}
      >
        <TextField
          label="묶음 이름"
          placeholder="예: 학년 협의회, 독서 행사 담당"
          value={saveName || ''}
          onChange={(_, v) => setSaveName(v || '')}
          onKeyDown={(e) => e.key === 'Enter' && saveGroup()}
          autoFocus
        />
        <DialogFooter>
          <PrimaryButton text="저장" disabled={!(saveName || '').trim()} onClick={saveGroup} />
          <DefaultButton text="취소" onClick={() => setSaveName(undefined)} />
        </DialogFooter>
      </Dialog>
      {confirmEl}
    </div>
  );
}
