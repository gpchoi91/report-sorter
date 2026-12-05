import * as React from 'react';
import {
  Checkbox,
  ComboBox,
  DefaultButton,
  Dropdown,
  IComboBoxOption,
  IDropdownOption,
  Link,
  MessageBar,
  MessageBarType,
  Pivot,
  PivotItem,
  PrimaryButton,
  ProgressIndicator,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppConfig } from '../services/config';
import { Graph } from '../services/graph';
import { IHomeroom, IStudent, IStudentRef, classKey, currentSchoolYear, shortName, toStudentId } from '../services/classify';
import { IClassResult, IPlan, IPlanItem, buildChatHtml, buildPlan, resplitExcel, runPlan } from '../services/processor';
import { listActivityNames } from '../services/activities';
import { IUploadHistory, addHistory, clearHistory, loadHistory, similarNames } from '../services/history';
import { Steps } from './Steps';
import { Guide } from './Guide';
import { filesFromDrop, filesFromInput, pathOf } from './folderPick';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
  appLink?: string;
}

const ACCEPT = '.hwp,.hwpx,.xlsx,.xls,.xlsm,.zip,.pdf,.doc,.docx,.ppt,.pptx,.jpg,.jpeg,.png,.txt';
const UNASSIGNED = '-';
const STEPS = ['활동 정보', '파일 선택', '분류 확인', '완료'];

function studentText(s: IStudent | IStudentRef): string {
  const n = (s as IStudent).name;
  return n ? `${toStudentId(s)} ${n}` : toStudentId(s);
}

const reasonText: Record<IPlanItem['reason'], string> = {
  id: '학번으로 찾음',
  name: '이름으로 찾음',
  class: '반 표기로 찾음',
  excel: '엑셀에서 나눔',
  none: '반을 못 찾음',
  ambiguous: '여러 반이 적혀 있음'
};

function fmtWhen(iso: string): string {
  const d = new Date(iso);
  const p = (n: number): string => (n < 10 ? `0${n}` : String(n));
  return `${d.getMonth() + 1}/${d.getDate()} ${p(d.getHours())}:${p(d.getMinutes())}`;
}

type LogLine = { t: string; l: string };

export function UploadView(props: IProps): React.ReactElement {
  const user = props.data.me.mail || props.data.me.userPrincipalName || props.data.me.id;
  const [tab, setTab] = React.useState<'upload' | 'history'>('upload');
  const [history, setHistory] = React.useState<IUploadHistory[]>(() => loadHistory(user));

  return (
    <>
      <Pivot selectedKey={tab} onLinkClick={(i) => i && setTab(i.props.itemKey as 'upload' | 'history')}>
        <PivotItem headerText="보고서 올리기" itemKey="upload" itemIcon="Upload" />
        <PivotItem headerText={`내가 올린 기록 (${history.length})`} itemKey="history" itemIcon="History" />
      </Pivot>
      <div style={{ marginTop: 12 }}>
        {tab === 'upload' ? (
          <UploadFlow {...props} onSaved={(year, act, r) => setHistory(addHistory(user, year, act, r))} />
        ) : (
          <HistoryList
            list={history}
            onClear={() => {
              if (!window.confirm('이 브라우저에 남은 기록을 지울까요? (SharePoint에 저장된 파일은 그대로입니다)')) return;
              clearHistory(user);
              setHistory([]);
            }}
          />
        )}
      </div>
    </>
  );
}

// ======================= 올리기 흐름 =======================

function UploadFlow({
  data,
  graph,
  config,
  appLink,
  onSaved
}: IProps & { onSaved: (year: number, activity: string, r: IClassResult[]) => void }): React.ReactElement {
  const thisYear = currentSchoolYear();
  const [year, setYear] = React.useState<number>(thisYear);
  const [activity, setActivity] = React.useState('');
  const [known, setKnown] = React.useState<string[]>([]);
  const [files, setFiles] = React.useState<File[]>([]);
  const [plan, setPlan] = React.useState<IPlan | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [progress, setProgress] = React.useState<{ done: number; total: number } | undefined>();
  const [notify, setNotify] = React.useState(true);
  const [note, setNote] = React.useState('');
  const [log, setLog] = React.useState<LogLine[]>([]);
  const [results, setResults] = React.useState<IClassResult[] | undefined>();
  const [dragOver, setDragOver] = React.useState(false);
  const [error, setError] = React.useState<string | undefined>();
  const [selected, setSelected] = React.useState<Set<string>>(new Set());
  const [bulkTarget, setBulkTarget] = React.useState<string | undefined>();
  const inputRef = React.useRef<HTMLInputElement>(null);
  const folderRef = React.useRef<HTMLInputElement>(null);

  // React 타입에 없는 webkitdirectory 속성은 직접 붙인다
  React.useEffect(() => {
    const el = folderRef.current;
    if (el) {
      el.setAttribute('webkitdirectory', '');
      el.setAttribute('directory', '');
    }
  }, []);

  // 활동명 자동완성: 그 학년도에 이미 있는 활동 폴더 이름
  React.useEffect(() => {
    let alive = true;
    listActivityNames(graph, data.driveId, config.rootFolder, year)
      .then((n) => alive && setKnown(n))
      .catch(() => alive && setKnown([]));
    return () => {
      alive = false;
    };
  }, [graph, data.driveId, config.rootFolder, year]);

  const actOptions: IComboBoxOption[] = React.useMemo(() => known.map((k) => ({ key: k, text: k })), [known]);
  const similar = React.useMemo(() => similarNames(activity, known), [activity, known]);

  const classOptions: IDropdownOption[] = React.useMemo(
    () => [
      { key: UNASSIGNED, text: '반 미지정 (저장 안 함)' },
      ...data.homerooms.map((h) => ({
        key: classKey(h.grade, h.cls),
        text: `${h.grade}학년 ${h.cls}반 (${h.teacherName})`
      }))
    ],
    [data.homerooms]
  );

  const step = results ? 3 : plan ? 2 : activity.trim() ? 1 : 0;

  const addFiles = (list: FileList | File[] | null): void => {
    if (!list || !list.length) return;
    // input 값을 비우기 전에 복사해 둔다. 폴더 안 경로도 함께 기억한다
    const picked = Array.isArray(list) ? list : filesFromInput(list);
    setFiles((prev) => {
      const seen = new Set(prev.map((f) => `${pathOf(f)}|${f.size}`));
      return [...prev, ...picked.filter((f) => !seen.has(`${pathOf(f)}|${f.size}`))];
    });
    setPlan(undefined);
  };

  const analyze = async (): Promise<void> => {
    setError(undefined);
    setBusy('파일을 살펴보는 중...');
    setSelected(new Set());
    try {
      setPlan(await buildPlan(files, data.students, (s) => setBusy(s)));
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
    }
  };

  const moveItems = (ids: string[], key: string): void => {
    if (!plan) return;
    const set = new Set(ids);
    setPlan({
      ...plan,
      items: plan.items.map((i) => {
        if (!set.has(i.id)) return i;
        if (key === UNASSIGNED) return { ...i, grade: undefined, cls: undefined };
        const [g, c] = key.split('-').map(Number);
        return { ...i, grade: g, cls: c };
      })
    });
  };

  const toggle = (id: string, on: boolean): void => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (on) next.add(id);
      else next.delete(id);
      return next;
    });
  };

  const chooseColumn = async (excelKey: string, sheet: string, col: number): Promise<void> => {
    if (!plan) return;
    setBusy('엑셀을 다시 나누는 중...');
    try {
      setPlan(await resplitExcel(plan, excelKey, sheet, col, data.students));
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
    }
  };

  const run = async (): Promise<void> => {
    if (!plan) return;
    const ready = plan.items.filter((i) => i.grade && i.cls);
    const skipped = plan.items.length - ready.length;
    if (skipped > 0 && !window.confirm(`반을 정하지 않은 파일 ${skipped}개는 저장하지 않습니다. 계속할까요?`)) return;
    setLog([]);
    setBusy('저장하는 중...');
    try {
      const act = activity.trim();
      const r = await runPlan(ready, {
        graph,
        driveId: data.driveId,
        rootFolder: config.rootFolder,
        year,
        activity: act,
        homerooms: data.homerooms,
        me: data.me,
        notify,
        note,
        appLink,
        onLog: (t, l = 'info') => setLog((prev) => [...prev, { t, l }]),
        onProgress: (done, total) => setProgress({ done, total })
      });
      setResults(r);
      onSaved(year, act, r);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
      setProgress(undefined);
    }
  };

  const reset = (keepActivity = false): void => {
    setFiles([]);
    setPlan(undefined);
    setResults(undefined);
    setLog([]);
    setError(undefined);
    setSelected(new Set());
    setNote('');
    if (!keepActivity) setActivity('');
  };

  // ---------- 결과 화면 ----------
  if (results) {
    const ok = results.filter((r) => r.errors.length === 0).length;
    const files = results.reduce((n, r) => n + r.uploaded, 0);
    return (
      <>
        <Steps steps={STEPS} current={4} />
        <Guide title="④ 완료: 저장이 끝났습니다">
          <ul>
            <li>파일은 반마다 <b>학년반(담임) › 활동명</b> 폴더에 저장되었고, 반 폴더의 <b>참여기록 엑셀</b>에 학생별로 한 줄씩 적혔습니다.</li>
            <li>알림 칸이 &apos;보냄&apos;이면 그 반 담임 선생님께 Teams 채팅이 갔습니다. 선생님 본인 반은 알림을 보내지 않습니다.</li>
            <li>&apos;열기&apos;를 누르면 SharePoint 폴더를 바로 확인할 수 있습니다. 붉은 줄은 문제가 있던 반이니 아래 내용을 확인해 주세요.</li>
            <li>같은 활동의 파일이 더 있으면 &apos;같은 활동으로 더 올리기&apos;를 누르세요. 같은 이름의 파일은 덮어쓰지 않고 (2)를 붙여 따로 보관합니다.</li>
          </ul>
        </Guide>
        <MessageBar messageBarType={ok === results.length ? MessageBarType.success : MessageBarType.warning}>
          파일 {files}개를 {results.length}개 반에 저장했습니다.
          {ok < results.length && ` 문제가 있는 반이 ${results.length - ok}개 있습니다. 아래 붉은 줄을 확인해 주세요.`}
        </MessageBar>
        <div className={styles.section}>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>담임</th>
                  <th>파일</th>
                  <th>학생</th>
                  <th>알림</th>
                  <th>폴더</th>
                </tr>
              </thead>
              <tbody>
                {results.map((r) => (
                  <tr key={`${r.grade}-${r.cls}`} className={r.errors.length ? styles.bad : undefined}>
                    <td>
                      {r.grade}학년 {r.cls}반
                    </td>
                    <td>{r.teacher || '-'}</td>
                    <td>{r.uploaded}개</td>
                    <td>{r.students.length}명</td>
                    <td>{notifyText(r.notified, notify)}</td>
                    <td>
                      {r.folderUrl ? (
                        <Link href={r.folderUrl} target="_blank">
                          열기
                        </Link>
                      ) : (
                        '-'
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {results.some((r) => r.errors.length) && (
            <ul className={styles.errText}>
              {results.flatMap((r) => r.errors.map((e, i) => <li key={`${r.grade}-${r.cls}-${i}`}>{`${r.grade}학년 ${r.cls}반: ${e}`}</li>))}
            </ul>
          )}
        </div>
        <LogBox log={log} />
        <div className={styles.row}>
          <PrimaryButton text="같은 활동으로 더 올리기" onClick={() => reset(true)} />
          <DefaultButton text="새 활동 올리기" onClick={() => reset(false)} />
        </div>
      </>
    );
  }

  const unassignedItems = plan ? plan.items.filter((i) => !i.grade || !i.cls) : [];
  const groups = plan ? groupByClass(plan.items, data.homerooms) : [];
  const excelWarnings = plan
    ? plan.excels.flatMap((e) =>
        e.analysis.sheets
          .filter((s) => s.mode === 'unknown' || s.unassignedRows.length > 0)
          .map((s) => ({ excel: e, sheet: s }))
      )
    : [];
  const running = !!progress;

  return (
    <>
      <Steps steps={STEPS} current={step} />
      {step === 0 && (
        <Guide title="① 활동 정보: 어떤 활동의 보고서인지 적어 주세요">
          <ul>
            <li><b>학년도</b>는 보통 그대로 두면 됩니다(3월부터 새 학년도).</li>
            <li><b>활동명</b>은 담임 선생님이 보는 폴더 이름이 됩니다. 예: &apos;과학 탐구 보고서&apos;, &apos;1학기 독서 감상문&apos;.</li>
            <li>다른 반에 이미 올린 활동이면 목록에서 <b>같은 이름을 골라</b> 주세요. 이름이 조금이라도 다르면 폴더가 따로 생깁니다.</li>
          </ul>
        </Guide>
      )}
      {step === 1 && (
        <Guide title="② 파일 선택: 학생 보고서를 한꺼번에 넣으세요">
          <ul>
            <li>파일 이름에 <b>학번(10415)</b>, <b>1-4-15</b>, <b>1학년4반15번</b> 중 하나가 있으면 반을 자동으로 찾습니다. 학생 이름만 있어도 명단에서 찾아봅니다.</li>
            <li>hwp, hwpx, 엑셀, pdf는 물론 <b>zip 파일</b>과 <b>폴더</b>도 그대로 넣으면 안을 풀어 나눕니다. &apos;1학년 4반&apos;처럼 반 이름이 붙은 폴더도 알아봅니다.</li>
            <li>여러 학생이 한 <b>엑셀</b>에 모여 있으면(한 줄에 한 학생, 또는 한 시트에 한 학생) 반별 엑셀로 나눠 줍니다.</li>
            <li>잘못 넣은 파일은 ✕로 빼고, 다 넣었으면 <b>분류 미리보기</b>를 누르세요. 아직 아무것도 저장되지 않습니다.</li>
          </ul>
        </Guide>
      )}
      {step === 2 && (
        <Guide title="③ 분류 확인: 반이 맞는지 보고 저장하세요">
          <ul>
            <li>카드 하나가 한 반입니다. 파일 아래 회색 글씨는 누구의 보고서로 보았는지와 그 근거입니다.</li>
            <li><b>빨간 카드</b>는 반을 찾지 못한 파일입니다. 오른쪽에서 반을 고르거나 ✕로 빼세요. 고르지 않으면 저장하지 않습니다.</li>
            <li>여러 파일을 체크하면 위에 막대가 나타나 <b>한 번에 다른 반으로 옮길</b> 수 있습니다.</li>
            <li>아래에서 담임 선생님께 갈 <b>채팅을 미리 보고</b>, 필요하면 함께 보낼 말을 적은 뒤 &apos;저장하고 알림 보내기&apos;를 누르세요.</li>
          </ul>
        </Guide>
      )}
      {error && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)} isMultiline>
          {error}
        </MessageBar>
      )}

      {/* ① 활동 정보 + ② 파일 선택 */}
      <div className={styles.section}>
        <div className={styles.row}>
          <Dropdown
            label="학년도"
            selectedKey={year}
            onChange={(_, o) => o && setYear(Number(o.key))}
            options={[thisYear - 1, thisYear, thisYear + 1].map((y) => ({ key: y, text: `${y}학년도` }))}
            styles={{ root: { width: 130 } }}
            disabled={running}
          />
          <ComboBox
            label="활동명"
            required
            allowFreeform
            autoComplete="on"
            placeholder={known.length ? '새로 입력하거나 이미 있는 활동에서 고르세요' : '예: 과학 탐구 보고서'}
            options={actOptions}
            text={activity}
            onChange={(_, o, __, v) => setActivity(o ? String(o.text) : v || '')}
            onInputValueChange={(v) => setActivity(v)}
            styles={{ root: { flex: 1, minWidth: 220 }, container: { flex: 1, minWidth: 220 } }}
            disabled={running}
          />
        </div>
        {activity.trim() && known.includes(activity.trim()) && (
          <p className={styles.muted}>이미 있는 활동입니다. 같은 활동 폴더에 이어서 저장합니다.</p>
        )}
        {similar.length > 0 && (
          <MessageBar messageBarType={MessageBarType.warning} isMultiline>
            비슷한 활동명이 이미 있습니다. 같은 활동이면 그 이름을 눌러 맞춰 주세요(다르면 반마다 폴더가 따로 생깁니다):{' '}
            {similar.slice(0, 5).map((s, i) => (
              <React.Fragment key={s}>
                {i > 0 && ', '}
                <Link onClick={() => setActivity(s)}>{s}</Link>
              </React.Fragment>
            ))}
          </MessageBar>
        )}

        <div
          className={`${styles.drop} ${dragOver ? styles.active : ''}`}
          role="button"
          tabIndex={0}
          onClick={() => !running && inputRef.current?.click()}
          onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            if (running) return;
            setBusy('폴더를 읽는 중...');
            filesFromDrop(e.dataTransfer)
              .then((list) => addFiles(list))
              .catch((err: Error) => setError(`폴더를 읽지 못했습니다: ${err.message}`))
              .finally(() => setBusy(undefined));
          }}
        >
          <div className={styles.dropIcon}>📂</div>
          파일이나 폴더를 여기로 끌어 놓거나 눌러서 파일을 고르세요
          <div className={styles.muted}>hwp, hwpx, 엑셀, zip, 폴더(안의 하위 폴더까지) 모두 한 번에 올릴 수 있습니다</div>
        </div>
        <div className={styles.row} style={{ marginBottom: 8 }}>
          <DefaultButton text="파일 고르기" iconProps={{ iconName: 'Page' }} disabled={running} onClick={() => inputRef.current?.click()} />
          <DefaultButton
            text="폴더 고르기"
            iconProps={{ iconName: 'FabricFolder' }}
            disabled={running}
            onClick={() => folderRef.current?.click()}
          />
        </div>
        <input
          ref={folderRef}
          type="file"
          multiple
          style={{ display: 'none' }}
          onChange={(e) => {
            addFiles(e.target.files);
            e.target.value = '';
          }}
        />
        <input
          ref={inputRef}
          type="file"
          multiple
          accept={ACCEPT}
          style={{ display: 'none' }}
          onChange={(e) => {
            addFiles(e.target.files);
            e.target.value = '';
          }}
        />
        {files.length > 0 && (
          <p className={styles.chips}>
            {fileChips(files).map((t, i) => (
              <span key={i} title={t.title} className={styles.chip}>
                {t.text}
                <button
                  type="button"
                  className={styles.chipX}
                  aria-label={`${t.title} 빼기`}
                  title="목록에서 빼기"
                  disabled={running}
                  onClick={() => {
                    setFiles((prev) => prev.filter((f) => !t.remove.has(f)));
                    setPlan(undefined);
                  }}
                >
                  ✕
                </button>
              </span>
            ))}{' '}
            <Link onClick={() => reset(true)} disabled={running}>
              모두 지우기
            </Link>
          </p>
        )}
        <div className={styles.row}>
          <PrimaryButton
            text={plan ? '다시 분류하기' : '분류 미리보기'}
            iconProps={{ iconName: 'BulletedList' }}
            disabled={!files.length || !!busy}
            onClick={analyze}
          />
          {!activity.trim() && files.length > 0 && <span className={styles.muted}>활동명을 먼저 입력해 주세요.</span>}
        </div>
      </div>

      {busy && !running && <Spinner size={SpinnerSize.medium} label={busy} />}

      {/* ③ 분류 확인 */}
      {plan && (
        <div className={styles.section}>
          <h3 className={styles.h3}>
            분류 결과: 파일 {plan.items.length}개 · {groups.filter((g) => g.key !== UNASSIGNED).length}개 반
            {unassignedItems.length > 0 && <span className={styles.badText}> · 반 미지정 {unassignedItems.length}개</span>}
          </h3>

          {excelWarnings.map(({ excel, sheet }) => (
            <MessageBar key={excel.key + sheet.name} messageBarType={MessageBarType.warning} isMultiline>
              <b>{excel.fileName}</b> › 시트 <b>{sheet.name}</b>:{' '}
              {sheet.mode === 'unknown'
                ? '학생을 구분할 열을 찾지 못했습니다.'
                : `${sheet.unassignedRows.length}개 행의 반을 찾지 못해 빠졌습니다(행 ${sheet.unassignedRows.slice(0, 8).join(', ')}${sheet.unassignedRows.length > 8 ? ' …' : ''}).`}
              {sheet.columns.length > 0 && (
                <Dropdown
                  placeholder="학번(또는 이름)이 있는 열 고르기"
                  options={sheet.columns.map((c) => ({ key: c.index, text: c.title }))}
                  selectedKey={sheet.chosenCol || undefined}
                  onChange={(_, o) => o && chooseColumn(excel.key, sheet.name, Number(o.key))}
                  styles={{ root: { maxWidth: 320, marginTop: 4 } }}
                />
              )}
            </MessageBar>
          ))}

          {selected.size > 0 && (
            <div className={styles.bulkBar}>
              <span>선택한 파일 {selected.size}개를</span>
              <Dropdown
                placeholder="반 고르기"
                options={classOptions}
                selectedKey={bulkTarget}
                onChange={(_, o) => o && setBulkTarget(String(o.key))}
                styles={{ root: { width: 220 } }}
              />
              <PrimaryButton
                text="옮기기"
                disabled={!bulkTarget}
                onClick={() => {
                  moveItems(Array.from(selected), bulkTarget as string);
                  setSelected(new Set());
                }}
              />
              <DefaultButton text="선택 해제" onClick={() => setSelected(new Set())} />
            </div>
          )}

          <div className={styles.cardGrid}>
            {groups.map((g) => (
              <ClassCard
                key={g.key}
                group={g}
                selected={selected}
                onToggle={toggle}
                onToggleAll={(on) => g.items.forEach((i) => toggle(i.id, on))}
                classOptions={classOptions}
                onMove={(id, key) => moveItems([id], key)}
                onRemove={(id) => {
                  setPlan({ ...plan, items: plan.items.filter((x) => x.id !== id) });
                  toggle(id, false);
                }}
                isMine={!!g.hr && !!data.myClass && g.hr.grade === data.myClass.grade && g.hr.cls === data.myClass.cls}
              />
            ))}
          </div>

          <ChatPreview
            groups={groups.filter((g) => g.key !== UNASSIGNED)}
            activity={activity.trim()}
            uploader={data.me.displayName}
            myClass={data.myClass}
            notify={notify}
            setNotify={setNotify}
            note={note}
            setNote={setNote}
            appLink={appLink}
          />

          {/* ④ 저장 */}
          {running ? (
            <ProgressIndicator
              label={busy}
              description={`${progress!.done} / ${progress!.total}개 처리`}
              percentComplete={progress!.total ? progress!.done / progress!.total : undefined}
            />
          ) : (
            <div className={styles.row} style={{ marginTop: 16, alignItems: 'center' }}>
              <PrimaryButton
                text={notify ? '저장하고 알림 보내기' : '저장하기'}
                iconProps={{ iconName: 'CloudUpload' }}
                disabled={!!busy || !activity.trim() || plan.items.length === unassignedItems.length}
                onClick={run}
              />
              <DefaultButton text="처음부터" onClick={() => reset(false)} disabled={!!busy} />
              {!activity.trim() && <span className={styles.badText}>활동명을 입력해 주세요.</span>}
            </div>
          )}
          <p className={styles.muted}>
            저장 위치: 문서 › {config.rootFolder} › {year}학년도 › 학년반(담임) › {activity.trim() || '(활동명)'}
          </p>
        </div>
      )}

      {log.length > 0 && <LogBox log={log} />}
    </>
  );
}

/** 올릴 목록 표시: 폴더에서 온 파일은 폴더별로 묶어 '📁 이름 (n개)'로. remove는 지울 파일들 */
function fileChips(files: File[]): { text: string; title: string; remove: Set<File> }[] {
  const folders = new Map<string, Set<File>>();
  const out: { text: string; title: string; remove: Set<File> }[] = [];
  files.forEach((f) => {
    const p = pathOf(f);
    const i = p.indexOf('/');
    if (i > 0) {
      const k = p.slice(0, i);
      folders.set(k, (folders.get(k) || new Set<File>()).add(f));
    } else out.push({ text: f.name, title: f.name, remove: new Set([f]) });
  });
  folders.forEach((set, name) => out.unshift({ text: `📁 ${name} (파일 ${set.size}개)`, title: name, remove: set }));
  return out;
}

function notifyText(n: boolean | 'self', notify: boolean): string {
  if (n === 'self') return '본인 반(보내지 않음)';
  if (n) return '보냄';
  return notify ? '실패' : '끔';
}

// ---------- 반별 카드 ----------

interface IGroup {
  key: string;
  title: string;
  hr?: IHomeroom;
  items: IPlanItem[];
  students: string[];
}

function groupByClass(items: IPlanItem[], homerooms: IHomeroom[]): IGroup[] {
  const map = new Map<string, IPlanItem[]>();
  items.forEach((i) => {
    const k = i.grade && i.cls ? classKey(i.grade, i.cls) : UNASSIGNED;
    map.set(k, [...(map.get(k) || []), i]);
  });
  const out: IGroup[] = Array.from(map.entries()).map(([key, list]) => {
    const hr = key === UNASSIGNED ? undefined : homerooms.find((h) => classKey(h.grade, h.cls) === key);
    const studs = new Set<string>();
    list.forEach((i) => i.students.forEach((s) => studs.add(studentText(s))));
    let title = '반 미지정';
    if (key !== UNASSIGNED) {
      const [g, c] = key.split('-');
      title = `${g}학년 ${c}반`;
    }
    return { key, title, hr, items: list, students: Array.from(studs).sort() };
  });
  return out.sort((a, b) => {
    if (a.key === UNASSIGNED) return -1;
    if (b.key === UNASSIGNED) return 1;
    const [ag, ac] = a.key.split('-').map(Number);
    const [bg, bc] = b.key.split('-').map(Number);
    return ag - bg || ac - bc;
  });
}

function ClassCard({
  group,
  selected,
  onToggle,
  onToggleAll,
  classOptions,
  onMove,
  onRemove,
  isMine
}: {
  group: IGroup;
  selected: Set<string>;
  onToggle: (id: string, on: boolean) => void;
  onToggleAll: (on: boolean) => void;
  classOptions: IDropdownOption[];
  onMove: (id: string, key: string) => void;
  onRemove: (id: string) => void;
  isMine: boolean;
}): React.ReactElement {
  const bad = group.key === UNASSIGNED;
  const [open, setOpen] = React.useState(bad || group.items.length <= 4);
  const allOn = group.items.every((i) => selected.has(i.id));
  return (
    <div className={`${styles.classCard} ${bad ? styles.cardBad : ''}`}>
      <div className={styles.cardHead}>
        <Checkbox checked={allOn} onChange={(_, c) => onToggleAll(!!c)} ariaLabel={`${group.title} 전체 선택`} />
        <div style={{ flex: 1, minWidth: 0 }}>
          <strong>{group.title}</strong> {group.hr && <span className={styles.muted}>{group.hr.teacherName}</span>}
          {isMine && <span className={styles.tag}>내 반</span>}
          <div className={styles.muted}>
            파일 {group.items.length}개{group.students.length > 0 && ` · 학생 ${group.students.length}명`}
          </div>
        </div>
        <Link onClick={() => setOpen(!open)}>{open ? '접기' : '펼치기'}</Link>
      </div>
      {bad && <p className={styles.badText}>반을 찾지 못한 파일입니다. 반을 골라 주세요. 고르지 않으면 저장하지 않습니다.</p>}
      {open &&
        group.items.map((i) => (
          <div key={i.id} className={styles.fileRow}>
            <Checkbox checked={selected.has(i.id)} onChange={(_, c) => onToggle(i.id, !!c)} ariaLabel={i.fileName} />
            <div className={styles.fileMain}>
              <div className={styles.fileName} title={i.source}>
                {i.fileName}
              </div>
              <div className={styles.muted}>
                {i.students.length
                  ? i.students.slice(0, 3).map(studentText).join(', ') + (i.students.length > 3 ? ` 외 ${i.students.length - 3}명` : '')
                  : '학생 미확인'}{' '}
                · {reasonText[i.reason]}
              </div>
            </div>
            {bad && (
              <Dropdown
                placeholder="반 고르기"
                options={classOptions}
                selectedKey={UNASSIGNED}
                onChange={(_, o) => o && onMove(i.id, String(o.key))}
                styles={{ root: { width: 170 } }}
              />
            )}
            <button type="button" className={styles.chipX} title="이번에 올리지 않기" aria-label={`${i.fileName} 빼기`} onClick={() => onRemove(i.id)}>
              ✕
            </button>
          </div>
        ))}
    </div>
  );
}

// ---------- 채팅 미리보기 ----------

function ChatPreview({
  groups,
  activity,
  uploader,
  myClass,
  notify,
  setNotify,
  note,
  setNote,
  appLink
}: {
  groups: IGroup[];
  activity: string;
  uploader: string;
  myClass?: IHomeroom;
  notify: boolean;
  setNotify: (b: boolean) => void;
  note: string;
  setNote: (s: string) => void;
  appLink?: string;
}): React.ReactElement {
  const [pick, setPick] = React.useState<string | undefined>();
  const isSelf = (x: IGroup): boolean => !!myClass && !!x.hr && x.hr.grade === myClass.grade && x.hr.cls === myClass.cls;
  const g = groups.find((x) => x.key === pick) || groups.find((x) => !isSelf(x)) || groups[0];
  const targets = groups.filter((x) => !isSelf(x));
  return (
    <div className={styles.chatBox}>
      <Checkbox
        label={`담임 선생님께 Teams 채팅으로 알리기 (${targets.length}명)`}
        checked={notify}
        onChange={(_, c) => setNotify(!!c)}
      />
      {notify && groups.length > 0 && (
        <>
          {groups.some(isSelf) && (
            <p className={styles.muted}>선생님 본인 반은 자기 자신에게 채팅을 보낼 수 없어 알림을 보내지 않습니다.</p>
          )}
          <TextField
            label="함께 보낼 말 (선택)"
            placeholder="예: 생기부 기재 참고 부탁드립니다."
            multiline
            autoAdjustHeight
            value={note}
            onChange={(_, v) => setNote(v || '')}
          />
          <div className={styles.row} style={{ alignItems: 'center', marginTop: 8 }}>
            <span className={styles.muted}>미리보기:</span>
            <Dropdown
              options={groups.map((x) => ({ key: x.key, text: `${x.title} ${x.hr ? `(${x.hr.teacherName})` : ''}` }))}
              selectedKey={g?.key}
              onChange={(_, o) => o && setPick(String(o.key))}
              styles={{ root: { width: 220 } }}
            />
          </div>
          {g && (
            <div className={styles.chatBubble}>
              <div className={styles.chatFrom}>
                {shortName(uploader)} → {g.hr ? `${g.hr.teacherName} 선생님` : g.title}
                {isSelf(g) && <span className={styles.tag}>보내지 않음</span>}
              </div>
              <div
                // buildChatHtml은 모든 입력을 이스케이프한다
                dangerouslySetInnerHTML={{
                  __html: buildChatHtml({
                    activity: activity || '(활동명)',
                    classLabel: g.title,
                    uploader,
                    fileCount: g.items.length,
                    students: g.students,
                    folderUrl: '#',
                    note,
                    appLink: appLink ? '#' : undefined
                  })
                }}
              />
            </div>
          )}
        </>
      )}
    </div>
  );
}

// ---------- 내가 올린 기록 ----------

function HistoryList({ list, onClear }: { list: IUploadHistory[]; onClear: () => void }): React.ReactElement {
  if (!list.length)
    return (
      <MessageBar>
        아직 이 브라우저에서 올린 기록이 없습니다. 보고서를 올리면 여기에 활동별로 남습니다.
      </MessageBar>
    );
  return (
    <>
      {list.map((h) => (
        <details key={h.at} className={styles.section}>
          <summary className={styles.histHead}>
            <strong>{h.activity}</strong>
            <span className={styles.muted}>
              {fmtWhen(h.at)} · {h.year}학년도 · {h.classes.length}개 반 · 파일 {h.fileCount}개
              {h.classes.some((c) => c.errors) && ' · ⚠ 문제 있음'}
            </span>
          </summary>
          <div className={styles.tableWrap}>
            <table className={styles.table}>
              <thead>
                <tr>
                  <th>반</th>
                  <th>담임</th>
                  <th>파일</th>
                  <th>학생</th>
                  <th>알림</th>
                  <th>폴더</th>
                </tr>
              </thead>
              <tbody>
                {h.classes.map((c) => (
                  <tr key={`${c.grade}-${c.cls}`} className={c.errors ? styles.bad : undefined}>
                    <td>
                      {c.grade}학년 {c.cls}반
                    </td>
                    <td>{c.teacher || '-'}</td>
                    <td>{c.uploaded}개</td>
                    <td>{c.students}명</td>
                    <td>{notifyText(c.notified, true)}</td>
                    <td>
                      {c.folderUrl ? (
                        <Link href={c.folderUrl} target="_blank">
                          열기
                        </Link>
                      ) : (
                        '-'
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </details>
      ))}
      <p className={styles.muted}>
        기록은 이 브라우저(기기)에만 남습니다. <Link onClick={onClear}>기록 지우기</Link>
      </p>
    </>
  );
}

function LogBox({ log }: { log: LogLine[] }): React.ReactElement {
  const errors = log.filter((x) => x.l === 'error' || x.l === 'warn').length;
  return (
    <details className={styles.section} open={errors > 0}>
      <summary className={styles.muted}>
        자세한 처리 기록 ({log.length}줄{errors ? `, 문제 ${errors}건` : ''})
      </summary>
      <div className={styles.log}>
        {log.map((x, i) => (
          <div key={i} className={(styles as unknown as Record<string, string>)[x.l] || ''}>
            {x.t}
          </div>
        ))}
      </div>
    </details>
  );
}
