import * as React from 'react';
import {
  Checkbox,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  TextField
} from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppData, IAppConfig } from '../services/config';
import { Graph } from '../services/graph';
import { IStudent, IStudentRef, classKey, currentSchoolYear, toStudentId } from '../services/classify';
import { IClassResult, IPlan, IPlanItem, buildPlan, resplitExcel, runPlan } from '../services/processor';

interface IProps {
  data: IAppData;
  graph: Graph;
  config: IAppConfig;
}

const ACCEPT = '.hwp,.hwpx,.xlsx,.xls,.xlsm,.zip,.pdf,.doc,.docx,.ppt,.pptx,.jpg,.jpeg,.png,.txt';
const UNASSIGNED = '-';

function studentText(s: IStudent | IStudentRef): string {
  const n = (s as IStudent).name;
  return n ? `${toStudentId(s)} ${n}` : toStudentId(s);
}

const reasonText: Record<IPlanItem['reason'], string> = {
  id: '학번',
  name: '이름',
  class: '반 표기',
  excel: '엑셀 분리',
  none: '못 찾음',
  ambiguous: '여러 반 표기'
};

export function UploadView({ data, graph, config }: IProps): React.ReactElement {
  const thisYear = currentSchoolYear();
  const [year, setYear] = React.useState<number>(thisYear);
  const [activity, setActivity] = React.useState('');
  const [files, setFiles] = React.useState<File[]>([]);
  const [plan, setPlan] = React.useState<IPlan | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [notify, setNotify] = React.useState(true);
  const [log, setLog] = React.useState<{ t: string; l: string }[]>([]);
  const [results, setResults] = React.useState<IClassResult[] | undefined>();
  const [dragOver, setDragOver] = React.useState(false);
  const [error, setError] = React.useState<string | undefined>();
  const inputRef = React.useRef<HTMLInputElement>(null);

  const classOptions: IDropdownOption[] = React.useMemo(
    () => [
      { key: UNASSIGNED, text: '미분류 (저장 안 함)' },
      ...data.homerooms.map((h) => ({
        key: classKey(h.grade, h.cls),
        text: `${h.grade}학년 ${h.cls}반 (${h.teacherName})`
      }))
    ],
    [data.homerooms]
  );

  const addFiles = (list: FileList | null): void => {
    if (!list) return;
    setFiles((prev) => [...prev, ...Array.from(list)]);
    setPlan(undefined);
  };

  const analyze = async (): Promise<void> => {
    setError(undefined);
    setBusy('분석 중...');
    try {
      setPlan(await buildPlan(files, data.students, (s) => setBusy(s)));
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
    }
  };

  const setItemClass = (id: string, key: string): void => {
    if (!plan) return;
    setPlan({
      ...plan,
      items: plan.items.map((i) => {
        if (i.id !== id) return i;
        if (key === UNASSIGNED) return { ...i, grade: undefined, cls: undefined };
        const [g, c] = key.split('-').map(Number);
        return { ...i, grade: g, cls: c };
      })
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
      const r = await runPlan(ready, {
        graph,
        driveId: data.driveId,
        rootFolder: config.rootFolder,
        year,
        activity: activity.trim(),
        homerooms: data.homerooms,
        me: data.me,
        notify,
        onLog: (t, l = 'info') => setLog((prev) => [...prev, { t, l }])
      });
      setResults(r);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
    }
  };

  const reset = (): void => {
    setFiles([]);
    setPlan(undefined);
    setResults(undefined);
    setLog([]);
    setError(undefined);
  };

  // ---------- 결과 화면 ----------
  if (results) {
    const ok = results.filter((r) => r.errors.length === 0).length;
    return (
      <>
        <MessageBar messageBarType={ok === results.length ? MessageBarType.success : MessageBarType.warning}>
          {results.length}개 반 중 {ok}개 반을 문제없이 처리했습니다.
        </MessageBar>
        <div className={styles.section}>
          <table className={styles.table}>
            <thead>
              <tr>
                <th>반</th>
                <th>담임</th>
                <th>저장한 파일</th>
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
                  <td>{r.notified === 'self' ? '본인 반' : r.notified ? '보냄' : notify ? '실패' : '끔'}</td>
                  <td>{r.folderUrl ? <Link href={r.folderUrl} target="_blank">열기</Link> : '-'}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <LogBox log={log} />
        <PrimaryButton text="새 보고서 올리기" onClick={reset} />
      </>
    );
  }

  const unassigned = plan ? plan.items.filter((i) => !i.grade || !i.cls).length : 0;
  const classCount = plan ? new Set(plan.items.filter((i) => i.grade).map((i) => `${i.grade}-${i.cls}`)).size : 0;
  const excelWarnings = plan
    ? plan.excels.flatMap((e) =>
        e.analysis.sheets
          .filter((s) => s.mode === 'unknown' || s.unassignedRows.length > 0)
          .map((s) => ({ excel: e, sheet: s }))
      )
    : [];

  return (
    <>
      {error && (
        <MessageBar messageBarType={MessageBarType.error} onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}

      <div className={styles.section}>
        <div className={styles.row}>
          <Dropdown
            label="학년도"
            selectedKey={year}
            onChange={(_, o) => o && setYear(Number(o.key))}
            options={[thisYear - 1, thisYear, thisYear + 1].map((y) => ({ key: y, text: `${y}학년도` }))}
            styles={{ root: { width: 140 } }}
          />
          <TextField
            label="활동명"
            required
            placeholder="예: 과학 탐구 보고서"
            value={activity}
            onChange={(_, v) => setActivity(v || '')}
            styles={{ root: { flex: 1, minWidth: 240 } }}
          />
        </div>
        <div
          className={`${styles.drop} ${dragOver ? styles.active : ''}`}
          onClick={() => inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            addFiles(e.dataTransfer.files);
          }}
        >
          여기로 파일을 끌어 놓거나 눌러서 고르세요 (hwp, hwpx, 엑셀, zip 등 여러 개 가능)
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
        </div>
        {files.length > 0 && (
          <p className={styles.chips}>
            {files.map((f, i) => (
              <span key={i}>{f.name}</span>
            ))}{' '}
            <Link onClick={reset}>모두 지우기</Link>
          </p>
        )}
        <PrimaryButton text="분류 미리보기" disabled={!files.length || !!busy} onClick={analyze} />
      </div>

      {busy && <Spinner size={SpinnerSize.medium} label={busy} />}

      {plan && (
        <div className={styles.section}>
          <h3 style={{ marginTop: 0 }}>
            분류 결과: 파일 {plan.items.length}개 · {classCount}개 반
            {unassigned > 0 && <span style={{ color: '#a4262c' }}> · 미분류 {unassigned}개</span>}
          </h3>
          {unassigned > 0 && (
            <MessageBar messageBarType={MessageBarType.warning}>
              노란색 줄은 반을 찾지 못한 파일입니다. 오른쪽에서 반을 골라 주세요. 고르지 않으면 저장하지 않습니다.
            </MessageBar>
          )}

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

          <table className={styles.table}>
            <thead>
              <tr>
                <th>원본</th>
                <th>저장할 이름</th>
                <th>학생</th>
                <th>근거</th>
                <th style={{ width: 230 }}>반</th>
              </tr>
            </thead>
            <tbody>
              {plan.items.map((i) => (
                <tr key={i.id} className={!i.grade ? styles.bad : undefined}>
                  <td className={styles.muted}>{i.source}</td>
                  <td>{i.fileName}</td>
                  <td>
                    {i.students.slice(0, 5).map(studentText).join(', ')}
                    {i.students.length > 5 ? ` 외 ${i.students.length - 5}명` : ''}
                  </td>
                  <td>{reasonText[i.reason]}</td>
                  <td>
                    <Dropdown
                      selectedKey={i.grade && i.cls ? classKey(i.grade, i.cls) : UNASSIGNED}
                      options={classOptions}
                      onChange={(_, o) => o && setItemClass(i.id, String(o.key))}
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>

          <div className={styles.row} style={{ marginTop: 16, alignItems: 'center' }}>
            <Checkbox label="담임 선생님께 Teams 채팅으로 알리기" checked={notify} onChange={(_, c) => setNotify(!!c)} />
            <PrimaryButton
              text="저장하고 알림 보내기"
              disabled={!!busy || !activity.trim() || plan.items.length === unassigned}
              onClick={run}
            />
            <DefaultButton text="처음부터" onClick={reset} disabled={!!busy} />
            {!activity.trim() && <span className={styles.muted}>활동명을 입력해 주세요.</span>}
          </div>
          <p className={styles.muted}>
            저장 위치: 문서 › {config.rootFolder} › {year}학년도 › 학년반(담임) › {activity.trim() || '(활동명)'}
          </p>
        </div>
      )}

      {log.length > 0 && <LogBox log={log} />}
    </>
  );
}

function LogBox({ log }: { log: { t: string; l: string }[] }): React.ReactElement {
  return (
    <div className={`${styles.section} ${styles.log}`}>
      {log.map((x, i) => (
        <div key={i} className={(styles as unknown as Record<string, string>)[x.l] || ''}>
          {x.t}
        </div>
      ))}
    </div>
  );
}
