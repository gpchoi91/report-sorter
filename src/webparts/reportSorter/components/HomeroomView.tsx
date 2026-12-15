import * as React from 'react';
import { classFolderPath, folderTeacher, isYearBoundary, sameClassFolders, sameFolderTeacher } from '../services/classFolder';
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
import { IAppConfig, IAppData, myClasses } from '../services/config';
import { ACCOUNTS_LOADING_MSG, permissionWho } from '../services/names';
import { homeroomNotes } from '../services/access';
import { useSchoolAccounts } from './useSchoolAccounts';
import { Segment } from './LookupView';
import { Graph, IDriveItem, friendlyError, isStatus } from '../services/graph';
import { IHomeroom, IStudent, allNames, classFolderName, classKey, currentSchoolYear, toClassCode, toStudentId, yearFolderName } from '../services/classify';
import { ILogRow, activityKey, cancelNotSubmitted, normStudentId, readLog } from '../services/activities';
import { logKind } from '../services/participants';
import { FeatureIntro, FeaturePivot, FeatureTitle, Guide, useFirstTab } from './Guide';
import { copyText, useConfirm, useCopyFallback } from './Confirm';
import { buildZip } from '../services/zip';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  /** 우리 반 › 보고서 탭 안에 넣을 때: 그 반만, 제목·안내·반 고르기 없이 */
  embedded?: { grade: number; cls: number };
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

/** 이보다 크면 받기 전에 확인을 받는다 */
const BIG_ZIP_BYTES = 300 * 1024 * 1024;

function fmtDate(iso?: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return `${d.getMonth() + 1}/${d.getDate()} ${d.getHours()}:${d.getMinutes() < 10 ? '0' : ''}${d.getMinutes()}`;
}

export function HomeroomView({ data, graph, config, embedded }: IProps): React.ReactElement {
  // 두 반 담임이면 화면 위에서 반을 고른다(1.62.0). 첫 반은 예전과 같은 myClass
  // 이름만 적힌 줄은 같은 이름 규칙(권한: 누구인지 모르면 넣지 않고 안내)
  // 담임 반 열기는 권한이라 엄격하게(연결표까지 보고, 괄호 이름 줄은 내 계정이 그 이름으로 확인됐을 때만)
  // 학교 계정 목록은 처음 화면이 읽은 것과 같은 것(화면마다 판정이 달라지지 않게, C1·C2). 읽는 중이면 이메일 없는 이름 줄은 열지 않고 '확인 중'
  const school = useSchoolAccounts();
  const who = React.useMemo(() => permissionWho(data, school ? { school } : {}), [data, school]);
  const classes = React.useMemo(() => myClasses(data.homerooms, data.me, undefined, who), [data.homerooms, data.me, who]);
  const hrNotes = React.useMemo(() => homeroomNotes(data.homerooms, who, classes), [data.homerooms, who, classes]);
  const [pickedClass, setPickedClass] = React.useState<string | undefined>();
  const hr = embedded
    ? classes.find((h) => h.grade === embedded.grade && h.cls === embedded.cls)
    : classes.find((h) => classKey(h.grade, h.cls) === pickedClass) || classes[0];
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

  const [others, setOthers] = React.useState<IDriveItem[]>([]);
  const [confirm, confirmEl] = useConfirm();

  React.useEffect(() => {
    if (!hr) return;
    // 학년도를 빠르게 바꾸면 늦게 온 예전 응답이 화면을 덮지 않도록 한다
    let alive = true;
    setActivities(undefined);
    setMsg(undefined);
    setClassFolder(undefined);
    setLogFile(undefined);
    setOthers([]);
    (async () => {
      try {
        const path = await classFolderPath(graph, data.driveId, config.rootFolder, year, hr);
        const folder = await graph.getItemByPath(data.driveId, path);
        if (!alive) return;
        // 담임 이름만 다른 같은 반 폴더(담임 교체·지난 학년도)가 있으면 알려 준다
        if (!folder || (folder.name !== classFolderName(hr) && !sameFolderTeacher(folder.name, hr))) {
          const yf = await graph.getItemByPath(data.driveId, `${config.rootFolder}/${yearFolderName(year)}`).catch(() => undefined);
          const kids = yf ? await graph.listChildren(data.driveId, yf.id).catch(() => [] as IDriveItem[]) : [];
          if (!alive) return;
          const same = sameClassFolders(kids.filter((k) => k.folder).map((k) => k.name), hr);
          setOthers(kids.filter((k) => k.folder && same.indexOf(k.name) >= 0 && (!folder || k.id !== folder.id)));
        }
        setClassFolder(folder);
        if (!folder) {
          setActivities([]);
          return;
        }
        const children = await graph.listChildren(data.driveId, folder.id);
        if (!alive) return;
        setActivities(
          children
            .filter((c) => c.folder)
            .sort((a, b) => (b.lastModifiedDateTime || '').localeCompare(a.lastModifiedDateTime || ''))
            .map((f) => ({ folder: f }))
        );
        setLogFile(children.find((c) => c.file && /참여기록\.xlsx$/.test(c.name)));
      } catch (e) {
        if (!alive) return;
        // 오류가 나면 다른 학년도 폴더를 가리키는 버튼이 남지 않게 비운다
        setClassFolder(undefined);
        setLogFile(undefined);
        setMsg({ type: MessageBarType.error, text: `${year}학년도 보고서 목록을 불러오지 못했습니다. ${friendlyError(e)}` });
        setActivities([]);
      }
    })().catch(() => undefined);
    return () => {
      alive = false;
    };
  }, [hr, year, config.rootFolder, data.driveId, graph]);

  /** 3회차 C4: 이번 학년도에 연 반 폴더가 명단 담임 이름의 폴더가 아니면 그 폴더의 담임 이름('' = 괄호 없음) */
  // 담임 명단에 '김영수(국어)'처럼 괄호를 넣어도 폴더 '103(김영수)'는 같은 담임(괄호 뗀 이름으로 비교)
  const foreign = hr && classFolder && year === thisYear && classFolder.name !== classFolderName(hr) && !sameFolderTeacher(classFolder.name, hr) ? folderTeacher(classFolder.name) : undefined;

  // 판정 못 한 담임 줄: 까닭별로 한 줄씩, 조치 하나씩(C8)
  // 확인 중은 경고가 아니라 기다림: Spinner + 한 줄(4회차 D 낮음). 판정 못 한 까닭만 노란 상자로
  const denyNotes = hrNotes.notes.filter((t) => t !== ACCOUNTS_LOADING_MSG);
  const deniedEl = hrNotes.notes.length > 0 && (
    <>
      {hrNotes.pending.length > 0 && (
        <Spinner size={SpinnerSize.small} label={ACCOUNTS_LOADING_MSG} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '6px 0' } }} />
      )}
      {denyNotes.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          {denyNotes.map((t) => (
            <div key={t}>{t}</div>
          ))}
        </MessageBar>
      )}
    </>
  );

  if (!hr) {
    if (deniedEl) return deniedEl;
    return (
      <MessageBar messageBarType={MessageBarType.warning} isMultiline>
        담임 명단에서 {data.me.displayName} 선생님({data.me.mail || data.me.userPrincipalName})을 찾지 못했습니다. 학생
        통합 자료 &apos;반·담임&apos; 시트의 &apos;담임 이메일&apos;을 확인해 달라고 관리자에게 알려 주세요.
      </MessageBar>
    );
  }

  const code = toClassCode(hr.grade, hr.cls);

  const downloadZip = async (folders: IDriveItem[], zipName: string, withFolder: boolean): Promise<void> => {
    setMsg(undefined);
    try {
      setBusy('파일 목록을 모으는 중...');
      const all: { path: string; item: IDriveItem }[] = [];
      for (const f of folders) all.push(...(await collectFiles(graph, data.driveId, f, withFolder ? `${f.name}/` : '')));
      if (!all.length) {
        setMsg({ type: MessageBarType.info, text: '내려받을 파일이 없습니다.' });
        return;
      }
      const total = all.reduce((n, x) => n + (x.item.size || 0), 0);
      if (total > BIG_ZIP_BYTES) {
        setBusy(undefined);
        const ok = await confirm(
          `모두 약 ${Math.round(total / 1048576)}MB를 zip으로 받습니다.\n• 오래 걸리고 휴대폰에서는 실패할 수 있습니다.\n• 활동별로 나눠 받기를 권합니다.`,
          '그래도 받기'
        );
        if (!ok) return;
      }
      const files: { path: string; data: ArrayBuffer }[] = [];
      const missed: string[] = [];
      for (let i = 0; i < all.length; i++) {
        setBusy(`내려받는 중... (${i + 1}/${all.length})`);
        try {
          files.push({ path: all[i].path, data: await graph.downloadItem(all[i].item, data.driveId) });
        } catch (e) {
          // 목록을 읽은 뒤 지워졌거나 옮겨진 파일은 빼고 계속한다
          if (isStatus(e, 404) || isStatus(e, 410)) missed.push(all[i].path);
          else throw e;
        }
      }
      if (!files.length) {
        setMsg({ type: MessageBarType.error, text: '파일을 하나도 받지 못했습니다. 그사이 지워졌거나 옮겨졌을 수 있으니 앱을 닫았다 다시 연 뒤 다시 해 주세요.' });
        return;
      }
      setBusy('zip으로 묶는 중...');
      saveBlob(await buildZip(files), zipName);
      if (missed.length) {
        const list = allNames(missed, '개');
        setMsg({
          type: MessageBarType.warning,
          text: `${files.length}개 파일을 zip으로 받았습니다. ${missed.length}개는 그사이 지워졌거나 옮겨져 빠졌습니다: ${list}`
        });
      }
    } catch (e) {
      setMsg({ type: MessageBarType.error, text: `zip 만들기 실패: ${friendlyError(e)}` });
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
      {!embedded && <FeatureTitle feature="homeroom" icon="📥" name="보고서 확인하기" />}
      {!embedded && <FeatureIntro feature="homeroom" />}
      {!embedded && classes.length > 1 && (
        <div className={styles.row} style={{ alignItems: 'center', flexWrap: 'wrap', gap: 8, marginBottom: 8 }}>
          <span className={styles.muted}>담임인 반이 {classes.length}개입니다. 볼 반:</span>
          <Segment
            items={classes.map((h) => ({ key: classKey(h.grade, h.cls), text: `${h.grade}학년 ${h.cls}반` }))}
            value={classKey(hr.grade, hr.cls)}
            onChange={(k) => !busy && setPickedClass(k)}
          />
        </div>
      )}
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
                onClick={() => downloadZip(activities?.map((a) => a.folder) || [], `${code}_${year}학년도_전체보고서.zip`, true)}
              />
            </>
          )}
        </div>
      </div>

      {!embedded && <Guide id="homeroom" />}

      {embedded ? (
        // 우리 반 탭 줄 안이라 탭 줄을 또 두지 않고 고르기 단추로
        <div style={{ margin: '8px 0' }}>
          <Segment
            items={[
              { key: 'list', text: '활동별 보고서' },
              { key: 'matrix', text: '학생별 제출 현황' }
            ]}
            value={tab}
            onChange={(k) => setTab(k as 'list' | 'matrix')}
          />
        </div>
      ) : (
        <FeaturePivot feature="homeroom" selected={tab} onSelect={(k) => setTab(k as 'list' | 'matrix')} icons={{ list: 'FolderList', matrix: 'GridViewMedium' }} />
      )}
      {deniedEl}

      {msg && (
        <MessageBar messageBarType={msg.type} onDismiss={() => setMsg(undefined)}>
          {msg.text}
        </MessageBar>
      )}
      {foreign !== undefined && (
        <MessageBar messageBarType={isYearBoundary() ? MessageBarType.warning : MessageBarType.info} isMultiline>
          {isYearBoundary() ? '명단이 새 학년도로 바뀌었을 수 있습니다. ' : ''}
          지금 연 폴더는 {foreign ? `${foreign} 선생님 이름의 ` : ''}&apos;{classFolder!.name}&apos; 폴더라 학생이 다를 수 있습니다.
          {isYearBoundary() ? ' 새 학년도 담임 명단은 3월 1일 이후에 반영해 달라고 관리자에게 알려 주세요.' : ' 담임 교체가 아니라면 확인해 주세요.'}
        </MessageBar>
      )}
      {others.length > 0 && (
        <MessageBar isMultiline>
          {classFolder
            ? '같은 반 번호의 다른 폴더가 더 있습니다(담임 교체 등). 그 폴더의 보고서는 아래 목록에 없으니 직접 열어 확인해 주세요: '
            : `${year}학년도에는 담임 이름이 다른 같은 반 폴더가 있습니다. 학생이 다를 수 있으니 직접 열어 확인해 주세요: `}
          {others.map((o, i) => (
            <React.Fragment key={o.id}>
              {i > 0 && ', '}
              <Link href={o.webUrl} target="_blank">
                {o.name}
              </Link>
            </React.Fragment>
          ))}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.medium} label={busy} />}
      {!activities && <Spinner label="불러오는 중..." />}

      {tab === 'matrix' && (
        <SubmissionMatrix key={classKey(hr.grade, hr.cls)} graph={graph} data={data} config={config} year={year} hr={hr} />
      )}

      {tab === 'list' && activities && activities.length === 0 && !msg && (
        <MessageBar>아직 {year}학년도에 제출된 보고서가 없습니다. 🙋 미제출 표시만 있는 활동은 「학생별 제출 현황」에서 볼 수 있습니다.</MessageBar>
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
                        onClick={() => downloadZip([a.folder], `${code}_${a.folder.name}.zip`, false)}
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
      {confirmEl}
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
  hr
}: {
  graph: Graph;
  data: IAppData;
  config: IAppConfig;
  year: number;
  hr: IHomeroom;
}): React.ReactElement {
  const [logRows, setRows] = React.useState<ILogRow[] | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [show, setShow] = React.useState<'all' | 'done' | 'missing' | 'joined'>('all');
  const [pick, setPick] = React.useState<string>(ALL);
  const [showCopy, copyEl] = useCopyFallback();
  const [copied, setCopied] = React.useState<'done' | 'missing' | 'joined' | undefined>();
  const [confirm, confirmEl] = useConfirm();
  /** 취소하는 동작의 확인창: 닫는 단추를 '닫기'로(useConfirm의 cancelText 옵션) */
  const askWith = confirm as (message: string, okText?: string, opts?: { cancelText?: string }) => Promise<boolean>;
  const [reload, setReload] = React.useState(0);
  const [cancelErr, setCancelErr] = React.useState<string | undefined>();

  React.useEffect(() => {
    let alive = true;
    setRows(undefined);
    setErr(undefined);
    readLog(graph, data.driveId, config.rootFolder, year, hr)
      .then((r) => alive && setRows(r))
      .catch((e: unknown) => alive && setErr(friendlyError(e)));
    return () => {
      alive = false;
    };
  }, [graph, data.driveId, config.rootFolder, year, hr, reload]);

  if (err) return <MessageBar messageBarType={MessageBarType.error}>참여기록을 읽지 못했습니다: {err}</MessageBar>;
  if (!logRows) return <Spinner label="참여기록을 읽는 중..." />;

  // 띄어쓰기만 다른 활동명('활동1' / '활 동1')은 처음 나온 이름으로 묶는다
  const actName = new Map<string, string>();
  logRows.forEach((r) => {
    const k = activityKey(r.activity);
    if (!actName.has(k)) actName.set(k, r.activity);
  });
  const rows = logRows.map((r) => ({ ...r, activity: actName.get(activityKey(r.activity)) || r.activity }));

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
    const id = normStudentId(r.studentId);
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
  // 명단에 없는 학번(전학·반 이동 등)의 기록은 표에 안 나온다
  const rosterIds = new Set(students.map(toStudentId));
  const outside = rows.filter((r) => r.studentId && logKind(r.status, r.fileName) !== 'ignore' && !rosterIds.has(normStudentId(r.studentId)));
  const outsideWho = Array.from(new Set(outside.map((r) => `${normStudentId(r.studentId)}${r.name ? ` ${r.name}` : ''}`)));
  const pastYear = year !== currentSchoolYear();
  const info = shown.length === 1 ? rows.find((r) => r.activity === shown[0] && (r.description || r.areas || r.remark)) : undefined;
  const one = shown.length === 1;

  /** 잘못 표시된 미제출 취소(담임) */
  const cancel = async (s: IStudent, a: string, j: ILogRow): Promise<void> => {
    const ok = await askWith(
      `${s.num}번 ${s.name} 학생의 [${a}] '활동 참여·보고서 미제출' 표시를 취소합니다.\n• 참여기록 엑셀에는 '표시 취소'로 남습니다.` +
        (j.teacher ? `\n• 표시한 선생님: ${j.teacher}` : ''),
      '미제출 표시 취소하기',
      { cancelText: '닫기' }
    );
    if (!ok) return;
    setCancelErr(undefined);
    try {
      const n = await cancelNotSubmitted(graph, data.driveId, config.rootFolder, year, hr, [toStudentId(s)], a);
      if (!n) setCancelErr('참여기록에서 그 줄을 찾지 못했습니다. 다른 선생님이 엑셀을 고쳤을 수 있으니 다시 불러온 뒤 확인해 주세요.');
      setReload((x) => x + 1);
    } catch (e) {
      setCancelErr(friendlyError(e));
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
      {pastYear && (
        <MessageBar>
          지난 학년도 기록을 지금 명단({hr.grade}학년 {hr.cls}반 학생)과 맞춰 보여 줍니다. 학생이 바뀌었을 수 있으니 참여기록 엑셀에서 꼭
          확인해 주세요.
        </MessageBar>
      )}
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
      {outside.length > 0 && (
        <p className={styles.muted}>
          명단에 없는 학번의 기록 {outside.length}건은 표에서 빠졌습니다: {allNames(outsideWho, '명')}. 전학·반 이동 학생일 수 있습니다(반을 옮긴
          학생의 기록은 예전 반 폴더에 남습니다).
        </p>
      )}
      {copyEl}
    </div>
  );
}
