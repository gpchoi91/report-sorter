import * as React from 'react';
import {
  DefaultButton,
  Dropdown,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  Spinner,
  SpinnerSize
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph, IDriveItem } from '../services/graph';
import { IHomeroom, IStudent, classFolderName, currentSchoolYear, toClassCode, toStudentId, yearFolderName } from '../services/classify';
import { ILogRow, readLog } from '../services/activities';
import { Guide } from './Guide';
import { copyText, useCopyFallback } from './Confirm';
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
  const [tab, setTab] = React.useState<'list' | 'matrix'>('list');
  const [showCopy, copyEl] = useCopyFallback();

  const load = React.useCallback(async () => {
    if (!hr) return;
    setActivities(undefined);
    setMsg(undefined);
    const path = `${config.rootFolder}/${yearFolderName(year)}/${classFolderName(hr)}`;
    try {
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

      <Guide title="우리 반 보고서 보는 법">
        <ul>
          <li>다른 선생님이 우리 반 학생 보고서를 올리면 Teams 채팅으로 알림이 오고, 여기에 활동별로 모입니다.</li>
          <li><b>활동별 보고서</b>: 활동마다 <b>열기</b>로 폴더에 바로 들어가거나, <b>링크 복사</b>로 폴더 주소를 공유하거나, <b>zip 다운로드</b>로 한 번에 내려받을 수 있습니다. &apos;전체 zip 다운로드&apos;는 모든 활동을 한 파일로 받습니다.</li>
          <li><b>학생별 제출 현황</b>: 학생마다 어떤 활동을 냈는지 ✔로 보여 줍니다. 보고서를 하나 고르면 그 보고서를 <b>낸 학생</b>과 <b>안 낸 학생</b>만 따로 볼 수 있습니다.</li>
          <li><b>참여기록 엑셀</b>에는 학생·활동·제출 일시·담당 교사가 쌓여 있어 생활기록부 작성에 참고할 수 있습니다.</li>
        </ul>
      </Guide>

      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as 'list' | 'matrix')}>
        <PivotItem headerText="활동별 보고서" itemKey="list" itemIcon="FolderList" />
        <PivotItem headerText="학생별 제출 현황" itemKey="matrix" itemIcon="GridViewMedium" />
      </Pivot>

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
        <MessageBar>아직 {year}학년도에 제출된 보고서가 없습니다.</MessageBar>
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
        보고서는 SharePoint 문서 › {config.rootFolder} › {yearFolderName(year)} › {classFolderName(hr)} 에 저장되어 있습니다.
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
  const [show, setShow] = React.useState<'all' | 'done' | 'missing'>('all');
  const [pick, setPick] = React.useState<string>(ALL);
  const [showCopy, copyEl] = useCopyFallback();
  const [copied, setCopied] = React.useState<'done' | 'missing' | undefined>();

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
  }, [graph, data.driveId, config.rootFolder, year, hr, reloadKey]);

  if (err) return <MessageBar messageBarType={MessageBarType.error}>참여기록을 읽지 못했습니다: {err}</MessageBar>;
  if (!rows) return <Spinner label="참여기록을 읽는 중..." />;

  const students: IStudent[] = data.students
    .filter((s) => s.grade === hr.grade && s.cls === hr.cls)
    .sort((a, b) => a.num - b.num);
  const acts: string[] = [];
  rows.forEach((r) => {
    if (acts.indexOf(r.activity) < 0) acts.push(r.activity);
  });
  if (!acts.length) return <MessageBar>아직 {year}학년도 참여기록이 없습니다.</MessageBar>;

  // 학번 → 활동 → 파일 링크들
  const map = new Map<string, Map<string, ILogRow[]>>();
  rows.forEach((r) => {
    if (!r.studentId) return;
    const id = r.studentId.replace(/\D/g, '');
    const m = map.get(id) || new Map<string, ILogRow[]>();
    m.set(r.activity, [...(m.get(r.activity) || []), r]);
    map.set(id, m);
  });
  const done = (s: IStudent, a: string): ILogRow[] | undefined => map.get(toStudentId(s))?.get(a);
  const perAct = acts.map((a) => students.filter((s) => done(s, a)).length);
  // 보고서 하나를 고르면 그 열만, '전체'면 모든 보고서 기준(제출 = 모두 냄, 빠짐 = 하나라도 안 냄)
  const shown = pick !== ALL && acts.indexOf(pick) >= 0 ? [pick] : acts;
  const isDone = (s: IStudent): boolean => shown.every((a) => !!done(s, a));
  const doneCount = students.filter(isDone).length;
  const visible = students.filter((s) => (show === 'all' ? true : show === 'done' ? isDone(s) : !isDone(s)));
  const unknown = rows.filter((r) => !r.studentId).length;
  const info = shown.length === 1 ? rows.find((r) => r.activity === shown[0] && (r.description || r.areas || r.remark)) : undefined;
  const one = shown.length === 1;

  const copyList = async (which: 'done' | 'missing'): Promise<void> => {
    const text = students
      .filter((s) => (which === 'done' ? isDone(s) : !isDone(s)))
      .map((s) => `${s.num} ${s.name}`)
      .join(', ');
    const title = which === 'done' ? '낸 학생 명단' : '안 낸 학생 명단';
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
              ['missing', `${one ? '안 낸' : '빠진 것이 있는'} 학생 ${students.length - doneCount}`]
            ] as ['all' | 'done' | 'missing', string][]
          ).map(([k, t]) => (
            <button key={k} type="button" className={show === k ? styles.segOn : undefined} onClick={() => setShow(k)}>
              {t}
            </button>
          ))}
        </div>
        {doneCount > 0 && (
          <Link onClick={() => copyList('done')}>{copied === 'done' ? '✓ 복사했습니다' : `📋 ${one ? '낸' : '모두 낸'} 학생 명단 복사`}</Link>
        )}
        {students.length - doneCount > 0 && (
          <Link onClick={() => copyList('missing')}>
            {copied === 'missing' ? '✓ 복사했습니다' : `📋 ${one ? '안 낸' : '빠진 것이 있는'} 학생 명단 복사`}
          </Link>
        )}
      </div>
      {info && (
        <div className={styles.actInfo}>
          {info.description && <div>📝 {info.description}</div>}
          {info.areas && <div>📌 생기부 영역: {info.areas}</div>}
          {info.remark && <div>💬 비고: {info.remark}</div>}
          {info.teacher && <div className={styles.muted}>담당: {info.teacher} 선생님</div>}
        </div>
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
                          '·'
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
      {unknown > 0 && <p className={styles.muted}>학생을 확인하지 못한 기록 {unknown}건은 표에서 빠졌습니다(참여기록 엑셀에서 확인).</p>}
      {copyEl}
    </div>
  );
}
