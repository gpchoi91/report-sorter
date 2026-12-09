import * as React from 'react';
import { classFolderPath } from '../services/classFolder';
import {
  DefaultButton,
  Dropdown,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, IDriveItem } from '../services/graph';
import { IHomeroom, IStudent, classFolderName, currentSchoolYear, toClassCode, toStudentId, yearFolderName } from '../services/classify';
import { ILogRow, cancelNotSubmitted, readLog } from '../services/activities';
import { logKind } from '../services/participants';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { copyText, useConfirm, useCopyFallback } from './Confirm';
import { buildZip } from '../services/zip';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

interface IActivity {
  folder: IDriveItem;
  files?: IDriveItem[];
}

async function collectFiles(
  graph: Graph,
  driveId: string,
  folder: IDriveItem,
  prefix: string
): Promise<{ path: string; item: IDriveItem }[]> {
  const out: { path: string; item: IDriveItem }[] = [];
  const children = await graph.listChildren(driveId, folder.id);
  for (const c of children) {
    if (c.folder) out.push(...(await collectFiles(graph, driveId, c, `${prefix}${c.name}/`)));
    else out.push({ path: `${prefix}${c.name}`, item: c });
  }
  return out;
}

function saveBlob(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function fmtDate(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${d.getHours()}:${d.getMinutes() < 10 ? '0' : ''}${d.getMinutes()}`;
}

export function HomeroomView({ data, graph, config }: IProps): React.ReactElement {
  const hr = data.myClass;
  const thisYear = currentSchoolYear();
  const [year, setYear] = React.useState(thisYear);
  const [classFolder, setClassFolder] = React.useState<IDriveItem | undefined>();
  const [activities, setActivities] = React.useState<IActivity[] | undefined>();
  const [logFile, setLogFile] = React.useState<IDriveItem | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [msg, setMsg] = React.useState<{ type: MessageBarType; text: string } | undefined>();
  const firstTab = useFirstTab('homeroom') as 'list' | 'matrix';
  const [tab, setTab] = React.useState<'list' | 'matrix'>(firstTab);
  const [showCopy, copyEl] = useCopyFallback();

  const load = React.useCallback(async () => {
    if (!hr) return;
    setActivities(undefined);
    setMsg(undefined);
    try {
      const path = await classFolderPath(graph, data.driveId, config.rootFolder, year, hr);
      const folder = await graph.getItemByPath(data.driveId, path);
      setClassFolder(folder);
      if (!folder) {
        setActivities([]);
        return;
      }
      const children = await graph.listChildren(data.driveId, folder.id);
      setActivities(
        children
          .filter((c) => c.folder)
          .sort((a, b) => (b.lastModifiedDateTime || '').localeCompare(a.lastModifiedDateTime || ''))
          .map((f) => ({ folder: f }))
      );
      setLogFile(children.find((c) => c.file && /참여기록\.xlsx$/.test(c.name)));
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: (e as Error).message });
      setActivities([]);
    }
  }, [hr, year, config.rootFolder, data.driveId, graph]);

  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  if (!hr) {
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        담임 명단에서 {data.me.displayName} 선생님({data.me.mail || data.me.userPrincipalName})을 찾지 못했습니다. 담임
        명단 엑셀의 &apos;담임 이메일&apos;을 확인해 달라고 관리자에게 알려 주세요.
      </MessageBar>
    );
  }

  const code = toClassCode(hr.grade, hr.cls);

  const downloadZip = async (folders: IDriveItem[], zipName: string): Promise<void> => {
    setMsg(undefined);
    try {
      setBusy('파일 목록을 모으는 중...');
      const all: { path: string; item: IDriveItem }[] = [];
      for (const f of folders) all.push(...(await collectFiles(graph, data.driveId, f, folders.length > 1 ? `${f.name}/` : '')));
      if (!all.length) {
        setMsg({ type: MessageBarType.info, text: '내려받을 파일이 없습니다.' });
        return;
      }
      const files: { path: string; data: ArrayBuffer }[] = [];
      for (let i = 0; i < all.length; i++) {
        setBusy(`내려받는 중... (${i + 1}/${all.length})`);
        files.push({ path: all[i].path, data: await graph.downloadItem(all[i].item, data.driveId) });
      }
      setBusy('zip으로 묶는 중...');
      saveBlob(await buildZip(files), zipName);
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `zip 만들기 실패: ${(e as Error).message}` });
    } finally {
      setBusy(undefined);
    }
  };

  const copyLink = async (url: string): Promise<void> => {
    if (await copyText(url)) setMsg({ type: MessageBarType.success, text: '폴더 링크를 복사했습니다.' });
    else showCopy('폴더 링크', url);
  };

  return (
    <>
      <FeatureTitle feature="homeroom" icon="📥" name="보고서 확인하기" />
      <FeatureIntro feature="homeroom" />
      <div className={styles.section}>
        <div className={styles.row} style={{ alignItems: 'center' }}>
          <strong style={{ fontSize: 16 }}>
            {hr.grade}학년 {hr.cls}반 ({hr.teacherName})
          </strong>
          <Dropdown
            selectedKey={year}
            onChange={(_, o) => o && setYear(Number(o.key))}
            options={[thisYear - 1, thisYear].map((y) => ({ key: y, text: `${y}학년도` }))}
            styles={{ root: { width: 130 } }}
          />
          {classFolder && (
            <>
              <DefaultButton text="학년반 폴더 열기" href={classFolder.webUrl} target="_blank" />
              {logFile && <DefaultButton text="참여기록 엑셀 열기" href={logFile.webUrl} target="_blank" />}
              <PrimaryButton
                text="전체 zip 다운로드"
                disabled={!!busy || !activities?.length}
                onClick={() => downloadZip(activities?.map((a) => a.folder) || [], `${code}_${year}학년도_전체보고서.zip`)}
              />
            </>
          )}
        </div>
      </div>

      <Guide id="homeroom" />

      <FeaturePivot feature="homeroom" selected={tab} onSelect={(k) => setTab(k as 'list' | 'matrix')} icons={{ list: 'FolderList', matrix: 'GridViewMedium' }} />

      {msg && (
        <MessageBar messageBarType={msg.type} onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.medium} label={busy} />}
      {!activities && <Spinner label="불러오는 중..." />}

      {tab === 'matrix' && (
        <SubmissionMatrix graph={graph} data={data} config={config} year={year} hr={hr} reloadKey={activities} />
      )}

      {tab === 'list' && activities && activities.length === 0 && !msg && (
        <MessageBar>아직 {year}학년도에 제출된 보고서가 없습니다. 🙋 미제출 표시만 있는 활동은 「학생별 제출 현황」에서 볼 수 있어요.</MessageBar>
      )}

      {tab === 'list' && activities && activities.length > 0 && (
        <div className={`${styles.section} ${styles.tableWrap}`}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>활동명</th>
                <th>파일 수</th>
                <th>최근 제출</th>
                <th />
              </tr>
            </thead>
            <tbody>
              {activities.map((a) => (
                <tr key={a.folder.id}>
                  <td>
                    <Link href={a.folder.webUrl} target="_blank">
                      {a.folder.name}
                    </Link>
                  </td>
                  <td>{a.folder.folder?.childCount ?? '-'}</td>
                  <td>{fmtDate(a.folder.lastModifiedDateTime)}</td>
                  <td>
                    <div className={styles.actBtns}>
                      <DefaultButton
                        text="열기"
                        iconProps={{ iconName: 'OpenInNewWindow' }}
                        href={a.folder.webUrl}
                        target="_blank"
                        title="SharePoint 폴더를 새 창으로 엽니다"
                      />
                      <DefaultButton text="링크 복사" iconProps={{ iconName: 'Link' }} onClick={() => copyLink(a.folder.webUrl)} />
                      <DefaultButton
                        text="zip 다운로드"
                        iconProps={{ iconName: 'Download' }}
                        disabled={!!busy}
                        onClick={() => downloadZip([a.folder], `${code}_${a.folder.name}.zip`)}
                      />
                    </div>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      <p className={styles.muted}>
        보고서는 SharePoint 문서 › {config.rootFolder} › {yearFolderName(year)} › {classFolder ? classFolder.name : classFolderName(hr)} 에 저장되어 있습니다.
      </p>
      {copyEl}
    </>
  );
}

// ---------- 학생 × 활동 제출 현황 ----------

const ALL = '__all__';

function SubmissionMatrix({
  graph,
  data,
  config,
  year,
  hr,
  reloadKey
}: {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  year: number;
  hr: IHomeroom;
  reloadKey: unknown;
}): React.ReactElement {
  const [rows, setRows] = React.useState<ILogRow[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [show, setShow] = React.useState<'all' | 'done' | 'missing' | 'joined'>('all');
  const [pick, setPick] = React.useState<string>(ALL);
  const [showCopy, copyEl] = useCopyFallback();
  const [copied, setCopied] = React.useState<'done' | 'missing' | 'joined' | undefined>();
  const [confirm, confirmEl] = useConfirm();
  const [reload, setReload] = React.useState(0);
  const [cancelErr, setCancelErr] = React.useState<string | undefined>();

  React.useEffect(() => {
    let alive = true;
    setRows(undefined);
    setErr(undefined);
    readLog(graph, data.driveId, config.rootFolder, year, hr)
      .then((r) => alive && setRows(r))
      .catch((e: Error) => alive && setErr(e.message));
    return () => {
      alive = false;
    };
  }, [graph, data.driveId, config.rootFolder, year, hr, reloadKey, reload]);

  if (err) return <MessageBar messageBarType={MessageBarType.error}>참여기록을 읽지 못했습니다: {err}</MessageBar>;
  if (!rows) return <Spinner label="참여기록을 읽는 중..." />;

  const students: IStudent[] = data.students
    .filter((s) => s.grade === hr.grade && s.cls === hr.cls)
    .sort((a, b) => a.num - b.num);
  const acts: string[] = [];
  rows.forEach((r) => {
    // 취소·나중에 제출함 줄만 있는 활동은 열로 만들지 않는다
    if (logKind(r.status, r.fileName) !== 'ignore' && acts.indexOf(r.activity) < 0) acts.push(r.activity);
  });
  if (!acts.length) return <MessageBar>아직 {year}학년도 참여기록이 없습니다.</MessageBar>;

  // 학번 → 활동 → 파일 링크들('미제출(활동 참여)' 줄은 따로)
  const map = new Map<string, Map<string, ILogRow[]>>();
  const joinedMap = new Map<string, Map<string, ILogRow>>();
  rows.forEach((r) => {
    if (!r.studentId) return;
    const id = r.studentId.replace(/\D/g, '');
    const kind = logKind(r.status, r.fileName);
    if (kind === 'ignore') return; // 나중에 제출함·표시 취소
    if (kind === 'missing') {
      const j = joinedMap.get(id) || new Map<string, ILogRow>();
      j.set(r.activity, r);
      joinedMap.set(id, j);
      return;
    }
    const m = map.get(id) || new Map<string, ILogRow[]>();
    m.set(r.activity, [...(m.get(r.activity) || []), r]);
    map.set(id, m);
  });
  const done = (s: IStudent, a: string): ILogRow[] | undefined => map.get(toStudentId(s))?.get(a);
  /** 활동은 했지만 보고서를 안 냄(나중에 보고서를 내면 제출로 본다) */
  const joined = (s: IStudent, a: string): ILogRow | undefined => (done(s, a) ? undefined : joinedMap.get(toStudentId(s))?.get(a));
  const perAct = acts.map((a) => students.filter((s) => done(s, a)).length);
  // 보고서 하나를 고르면 그 열만, '전체'면 모든 보고서 기준(제출 = 모두 냄, 빠짐 = 하나라도 안 냄)
  const shown = pick !== ALL && acts.indexOf(pick) >= 0 ? [pick] : acts;
  const isDone = (s: IStudent): boolean => shown.every((a) => !!done(s, a));
  const doneCount = students.filter(isDone).length;
  const isJoined = (s: IStudent): boolean => shown.some((a) => !!joined(s, a));
  const joinedCount = students.filter(isJoined).length;
  const visible = students.filter((s) =>
    show === 'all' ? true : show === 'done' ? isDone(s) : show === 'joined' ? isJoined(s) : !isDone(s)
  );
  const unknown = rows.filter((r) => !r.studentId).length;
  const info = shown.length === 1 ? rows.find((r) => r.activity === shown[0] && (r.description || r.areas || r.remark)) : undefined;
  const one = shown.length === 1;

  /** 잘못 표시된 미제출 취소(담임) */
  const cancel = async (s: IStudent, a: string, j: ILogRow): Promise<void> => {
    const ok = await confirm(
      `${s.num}번 ${s.name} 학생의 [${a}] '활동 참여·보고서 미제출' 표시를 취소할까요? 참여기록 엑셀에는 '표시 취소'로 남습니다.${j.teacher ? ` (표시한 선생님: ${j.teacher})` : ''}`,
      '표시 취소'
    );
    if (!ok) return;
    setCancelErr(undefined);
    try {
      const n = await cancelNotSubmitted(graph, data.driveId, config.rootFolder, year, hr, [toStudentId(s)], a);
      if (!n) setCancelErr('참여기록에서 그 줄을 찾지 못했습니다. 다른 선생님이 엑셀을 고쳤을 수 있으니 다시 불러온 뒤 확인해 주세요.');
      setReload((x) => x + 1);
    } catch (e) {
      setCancelErr((e as Error).message);
    }
  };

  const copyList = async (which: 'done' | 'missing' | 'joined'): Promise<void> => {
    const text = students
      .filter((s) => (which === 'done' ? isDone(s) : which === 'joined' ? isJoined(s) : !isDone(s)))
      .map((s) => `${s.num} ${s.name}`)
      .join(', ');
    const title = which === 'done' ? '낸 학생 명단' : which === 'joined' ? '활동 참여·보고서 미제출 학생 명단' : '안 낸 학생 명단';
    if (await copyText(text)) {
      setCopied(which);
      setTimeout(() => setCopied(undefined), 2500);
    } else showCopy(title, text);
  };

  return (
    <div className={styles.section}>
      <div className={styles.row} style={{ alignItems: 'flex-end', marginBottom: 8 }}>
        <Dropdown
          label="보고서"
          selectedKey={one ? shown[0] : ALL}
          onChange={(_, o) => o && setPick(String(o.key))}
          options={[
            { key: ALL, text: `전체 보고서 (${acts.length}개)` },
            ...acts.map((a, i) => ({ key: a, text: `${a} (${perAct[i]}/${students.length})` }))
          ]}
          styles={{ root: { minWidth: 240 } }}
        />
        <div className={styles.segment} role="group" aria-label="학생 거르기">
          {(
            [
              ['all', `전체 학생 ${students.length}`],
              ['done', `${one ? '낸' : '모두 낸'} 학생 ${doneCount}`],
              ['missing', `${one ? '안 낸' : '빠진 것이 있는'} 학생 ${students.length - doneCount}`],
              ...(joinedCount > 0 ? [['joined', `🙋 미제출 표시 ${joinedCount}`]] : [])
            ] as ['all' | 'done' | 'missing' | 'joined', string][]
          ).map(([k, t]) => (
            <button key={k} type="button" className={show === k ? styles.segOn : undefined} onClick={() => setShow(k)}>
              {t}
            </button>
          ))}
        </div>
        <span className={styles.copyLinks}>
        {doneCount > 0 && (
          <Link onClick={() => copyList('done')}>{copied === 'done' ? '✓ 복사했습니다' : `📋 ${one ? '낸' : '모두 낸'} 학생 명단 복사`}</Link>
        )}
        {students.length - doneCount > 0 && (
          <Link onClick={() => copyList('missing')}>
            {copied === 'missing' ? '✓ 복사했습니다' : `📋 ${one ? '안 낸' : '빠진 것이 있는'} 학생 명단 복사`}
          </Link>
        )}
        {joinedCount > 0 && (
          <Link onClick={() => copyList('joined')}>{copied === 'joined' ? '✓ 복사했습니다' : '📋 미제출 표시 학생 명단 복사'}</Link>
        )}
        </span>
      </div>
      {info && (
        <div className={styles.actInfo}>
          {info.description && <div>📝 {info.description}</div>}
          {info.areas && <div>📌 생기부 영역: {info.areas}</div>}
          {info.remark && <div>💬 비고: {info.remark}</div>}
          {info.teacher && <div className={styles.muted}>담당: {info.teacher} 선생님</div>}
        </div>
      )}
      <div className={styles.legend}>
        <span className={styles.lgYes}>✔ 보고서 냄</span>
        <span className={styles.lgMiss}>🙋 미제출: 활동은 했지만 보고서 안 냄(눌러서 취소)</span>
        <span className={styles.lgNo}>− 기록 없음</span>
      </div>
      {cancelErr && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setCancelErr(undefined)}>
          표시를 취소하지 못했습니다: {cancelErr}
        </MessageBar>
      )}
      {visible.length === 0 && (
        <MessageBar messageBarType={MessageBarType.success}>
          {show === 'missing' ? '모든 학생이 제출했습니다. 🎉' : '아직 해당하는 학생이 없습니다.'}
        </MessageBar>
      )}
      {visible.length > 0 && (
      <div className={styles.tableWrap}>
        <table className={`${styles.table} ${styles.matrix}`}>
          <thead>
            <tr>
              <th className={styles.sticky}>번호 이름</th>
              {shown.map((a) => (
                <th key={a} title={a}>
                  {a}
                </th>
              ))}
              <th>합계</th>
            </tr>
          </thead>
          <tbody>
            {visible.map((s) => {
              const n = shown.filter((a) => done(s, a)).length;
              return (
                <tr key={toStudentId(s)}>
                  <td className={styles.sticky}>
                    {s.num} {s.name}
                  </td>
                  {shown.map((a) => {
                    const d = done(s, a);
                    const j = joined(s, a);
                    if (j) {
                      return (
                        <td key={a} className={styles.miss}>
                          <button
                            type="button"
                            className={styles.missCell}
                            title={`활동은 했지만 보고서를 내지 않음 (${j.teacher ? `${j.teacher} 선생님 표시, ` : ''}${j.when}) ${year !== currentSchoolYear() ? '' : ' · 눌러서 표시 취소'}`}
                            disabled={year !== currentSchoolYear()}
                            onClick={() => cancel(s, a, j)}
                          >
                            🙋 미제출
                          </button>
                        </td>
                      );
                    }
                    return (
                      <td key={a} className={d ? styles.yes : styles.no}>
                        {d ? (
                          d[0].url ? (
                            <Link href={d[0].url} target="_blank" title={d.map((x) => x.fileName).join(', ')}>
                              ✔
                            </Link>
                          ) : (
                            '✔'
                          )
                        ) : (
                          '−'
                        )}
                      </td>
                    );
                  })}
                  <td>
                    {n}/{shown.length}
                  </td>
                </tr>
              );
            })}
          </tbody>
          <tfoot>
            <tr>
              <td className={styles.sticky}>제출 인원</td>
              {shown.map((a) => (
                <td key={a}>
                  {perAct[acts.indexOf(a)]}/{students.length}
                </td>
              ))}
              <td />
            </tr>
          </tfoot>
        </table>
      </div>
      )}
      {confirmEl}
      {unknown > 0 && <p className={styles.muted}>학생을 확인하지 못한 기록 {unknown}건은 표에서 빠졌습니다(참여기록 엑셀에서 확인).</p>}
      {copyEl}
    </div>
  );
}
