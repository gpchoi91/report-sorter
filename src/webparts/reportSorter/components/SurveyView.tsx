import * as React from 'react';
import { Checkbox, DefaultButton, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { IAppConfig, IAppData } from '../services/config';
import { Graph } from '../services/graph';
import { classFolderName, classKey, currentSchoolYear, sanitizeName, shortName, toClassCode, yearFolderName } from '../services/classify';
import { loadWorkbook, sheetToRows } from '../services/excelSplit';
import {
  ISurveyParse,
  classWorkbook,
  findTable,
  missingText,
  parseResponses,
  pct,
  summarize,
  summaryWorkbook,
  surveyChatHtml,
  surveyNameOf
} from '../services/survey';
import { XLSX_TYPE, safeFileName, saveBlob } from '../services/download';
import { audit } from '../services/audit';
import { useConfirm } from './Confirm';
import { Guide } from './Guide';

interface IProps {
  graph: Graph;
  config: IAppConfig;
  data: IAppData;
  appName: string;
}

interface ISent {
  fileUrl?: string;
  folderUrl?: string;
  chat: 'ok' | 'self' | 'fail' | 'none';
  error?: string;
}

type Level = 'info' | 'ok' | 'warn' | 'error';

const GRADES = [1, 2, 3];

export function SurveyView(props: IProps): React.ReactElement {
  const { graph, config, data } = props;
  const [file, setFile] = React.useState<{ name: string; buf: ArrayBuffer }>();
  const [parse, setParse] = React.useState<ISurveyParse>();
  const [title, setTitle] = React.useState('');
  const [grades, setGrades] = React.useState<number[]>([]);
  const [off, setOff] = React.useState<string[]>([]);
  const [withMissing, setWithMissing] = React.useState(true);
  const [note, setNote] = React.useState('');
  const [busy, setBusy] = React.useState<string>();
  const [error, setError] = React.useState<string>();
  const [log, setLog] = React.useState<{ text: string; level: Level }[]>([]);
  const [sent, setSent] = React.useState<{ [k: string]: ISent }>({});
  const [dragOver, setDragOver] = React.useState(false);
  const inputRef = React.useRef<HTMLInputElement>(null);
  const [confirm, confirmEl] = useConfirm();

  const list = React.useMemo(() => (parse ? summarize(parse, data.students, data.homerooms, grades) : []), [parse, data, grades]);
  const chosen = list.filter((s) => off.indexOf(classKey(s.grade, s.cls)) < 0);
  const total = list.reduce((a, s) => a + s.total, 0);
  const got = list.reduce((a, s) => a + s.responses.length, 0);
  const myMail = (data.me.mail || data.me.userPrincipalName || '').toLowerCase();

  const open = async (f: File): Promise<void> => {
    setError(undefined);
    setSent({});
    setLog([]);
    if (!/\.(xlsx|xlsm|xls)$/i.test(f.name)) {
      setError('엑셀 파일(.xlsx)만 올릴 수 있습니다. Forms에서 받은 응답 엑셀을 골라 주세요.');
      return;
    }
    setBusy('엑셀을 읽는 중...');
    try {
      const buf = await f.arrayBuffer();
      const wb = await loadWorkbook(f.name, buf);
      const table = findTable(wb.worksheets.filter((w) => w.state !== 'hidden').map((w) => ({ name: w.name, rows: sheetToRows(w) })));
      if (!table || !table.rows.length) throw new Error("응답 표를 찾지 못했습니다. 첫 줄에 'ID·전자 메일·이름'이나 '학번' 같은 머리글이 있는 Forms 응답 엑셀인지 확인해 주세요.");
      const p = parseResponses(table, data.students);
      setFile({ name: f.name, buf });
      setParse(p);
      setTitle(surveyNameOf(f.name));
      setGrades(GRADES.filter((g) => p.matched.some((r) => r.grade === g)));
      setOff([]);
    } catch (e) {
      setParse(undefined);
      setFile(undefined);
      setError((e as Error).message);
    } finally {
      setBusy(undefined);
    }
  };

  const reset = (): void => {
    setFile(undefined);
    setParse(undefined);
    setSent({});
    setLog([]);
    setError(undefined);
  };

  const downloadSummary = async (): Promise<void> => {
    if (!parse) return;
    const buf = await summaryWorkbook(title || '설문', parse, list);
    saveBlob(new Blob([buf], { type: XLSX_TYPE }), `${safeFileName(title || '설문')}_반별 응답 현황.xlsx`);
  };

  const send = async (): Promise<void> => {
    if (!parse || !title.trim()) return;
    const targets = chosen.filter((s) => s.responses.length || s.missing.length);
    const ok = await confirm(
      `${targets.length}개 반에 '${title.trim()}' 반별 응답 엑셀(응답·미응답 시트)을 저장하고 담임 선생님께 1:1 채팅으로 알립니다. ` +
        '같은 설문 이름으로 다시 보내면 반 파일을 새 응답으로 바꿉니다.',
      '저장하고 보내기'
    );
    if (!ok) return;
    const name = sanitizeName(title.trim());
    const year = currentSchoolYear();
    const out: { [k: string]: ISent } = {};
    const lines: { text: string; level: Level }[] = [];
    const add = (text: string, level: Level = 'info'): void => {
      lines.push({ text, level });
      setLog(lines.slice());
    };
    setError(undefined);
    let chats = 0;
    for (let i = 0; i < targets.length; i++) {
      const s = targets[i];
      const k = classKey(s.grade, s.cls);
      const label = `${s.grade}학년 ${s.cls}반`;
      setBusy(`${label} 저장하는 중... (${i + 1}/${targets.length})`);
      const hr = s.teacher;
      if (!hr) {
        out[k] = { chat: 'none', error: '담임 명단에 없는 반' };
        add(`${label}: 담임 명단에 없는 반이라 건너뜁니다.`, 'warn');
        setSent({ ...out });
        continue;
      }
      const r: ISent = { chat: 'none' };
      out[k] = r;
      try {
        const path = `${config.rootFolder}/${yearFolderName(year)}/${classFolderName(hr)}/${name}`;
        const folder = await graph.ensureFolder(data.driveId, path);
        r.folderUrl = folder.webUrl;
        const buf = await classWorkbook(name, parse.table.header, s);
        const up = await graph.upload(data.driveId, `${path}/${name}_${toClassCode(s.grade, s.cls)}.xlsx`, buf, 'replace');
        r.fileUrl = up.webUrl;
        add(`${label}: 응답 ${s.responses.length}명 · 미응답 ${s.missing.length}명 파일 저장`, 'ok');
      } catch (e) {
        r.error = `저장 실패: ${(e as Error).message}`;
        add(`${label}: 파일을 저장하지 못했습니다 (${(e as Error).message})`, 'error');
        setSent({ ...out });
        continue;
      }
      if (hr.teacherEmail && hr.teacherEmail.toLowerCase() === myMail) {
        r.chat = 'self';
        add(`${label}: 선생님 반이라 채팅은 보내지 않았습니다.`);
      } else {
        try {
          const user = await graph.findUser(hr.teacherEmail, hr.teacherName);
          if (!user) throw new Error('담임 계정을 찾지 못함');
          await graph.sendOneOnOne(
            data.me.id,
            user.id,
            surveyChatHtml({ title: name, s, sender: shortName(data.me.displayName), fileUrl: r.fileUrl, folderUrl: r.folderUrl, withMissing, note, appName: props.appName })
          );
          r.chat = 'ok';
          chats++;
          add(`${label}: ${hr.teacherName} 선생님께 채팅 보냄`, 'ok');
        } catch (e) {
          r.chat = 'fail';
          r.error = `알림 실패: ${(e as Error).message}`;
          add(`${label}: 채팅을 보내지 못했습니다 (${(e as Error).message})`, 'warn');
        }
      }
      setSent({ ...out });
    }
    setBusy(undefined);
    audit('survey', '설문 결과 보냄', chats, name.slice(0, 40));
    const failed = Object.keys(out).filter((k) => out[k].error).length;
    add(failed ? `끝났습니다. ${failed}개 반은 위 표의 빨간 글씨를 확인해 주세요.` : `끝났습니다. ${targets.length}개 반 모두 저장했습니다.`, failed ? 'warn' : 'ok');
  };

  const toggleAll = (on: boolean): void => setOff(on ? [] : list.map((s) => classKey(s.grade, s.cls)));

  return (
    <div>
      <h2 className={styles.sectionTitle}>📊 설문 결과 모으기</h2>
      <Guide title="이렇게 씁니다">
        <ol>
          <li>
            Forms의 <b>응답</b> 탭에서 <b>Excel에서 열기</b>로 응답 엑셀을 받습니다. 엑셀이 웹에서 열리면 <b>파일 › 다른 이름으로 저장 › 복사본 다운로드</b>로 내려받으세요.
          </li>
          <li>받은 엑셀을 아래에 올리면 학생 계정 메일(또는 &lsquo;학번&rsquo; 질문, 이름)로 학생을 찾아 반별로 나누고, 반마다 응답하지 않은 학생을 셉니다.</li>
          <li>
            <b>저장하고 보내기</b>를 누르면 반 폴더(17. 학생보고서 › 학년도 › 반 › 설문 이름)에 우리 반 응답 엑셀을 저장하고 담임 선생님께 1:1 채팅으로 알립니다. 담임 선생님은
            <b> 보고서 확인하기</b>에서도 받을 수 있습니다.
          </li>
          <li>설문이 진행 중이면 나중에 새 응답 엑셀로 다시 보내세요. 같은 설문 이름이면 반 파일이 새것으로 바뀝니다.</li>
        </ol>
        <p className={styles.muted}>학생이 학교 계정으로 로그인해 응답하는 설문(&lsquo;조직 내 사용자만 응답&rsquo;)이면 가장 정확합니다. 같은 학생이 여러 번 냈으면 마지막 응답만 셉니다.</p>
      </Guide>

      {error && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setError(undefined)}>
          {error}
        </MessageBar>
      )}

      {!parse && (
        <div
          className={`${styles.drop} ${dragOver ? styles.active : ''}`}
          role="button"
          tabIndex={0}
          onClick={() => !busy && inputRef.current?.click()}
          onKeyDown={(e) => (e.key === 'Enter' || e.key === ' ') && inputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={() => setDragOver(false)}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            const f = e.dataTransfer.files[0];
            if (f && !busy) open(f).catch(() => undefined);
          }}
        >
          <div className={styles.dropIcon}>{dragOver ? '📥' : '📊'}</div>
          <div>
            <b>Forms 응답 엑셀을 여기로 끌어 놓으세요</b>
          </div>
          <div className={styles.muted}>또는 눌러서 파일 고르기 · .xlsx</div>
        </div>
      )}
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xlsm,.xls"
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          if (f) open(f).catch(() => undefined);
        }}
      />
      {busy && <Spinner size={SpinnerSize.medium} label={busy} />}

      {parse && file && (
        <>
          <div className={styles.section}>
            <div className={styles.row} style={{ alignItems: 'center', justifyContent: 'space-between' }}>
              <span>
                📄 <b>{file.name}</b> <span className={styles.muted}>· 시트 &lsquo;{parse.table.sheet}&rsquo; · 응답 {parse.table.rows.length}건</span>
              </span>
              <DefaultButton text="다른 파일 올리기" iconProps={{ iconName: 'OpenFile' }} disabled={!!busy} onClick={() => { reset(); inputRef.current?.click(); }} />
            </div>
            <div className={styles.stats} style={{ marginTop: 12 }}>
              <Stat icon="🧑‍🎓" value={`${got}/${total}`} label={`응답한 학생 (${pct(got, total)}%)`} />
              <Stat icon="⏳" value={String(total - got)} label="아직 안 한 학생" />
              <Stat icon="🏫" value={String(list.length)} label="반" />
              <Stat icon="❔" value={String(parse.unknown.length)} label="학생을 찾지 못한 응답" />
            </div>
            {parse.cols.email < 0 && parse.cols.id < 0 && (
              <MessageBar messageBarType={MessageBarType.warning} isMultiline>
                메일 칸과 학번 칸이 없어 이름으로만 학생을 찾았습니다. 이름이 같은 학생은 찾지 못합니다. 다음 설문에는 &lsquo;학번&rsquo; 질문을 넣거나 학교 계정으로만 응답하게 해 주세요.
              </MessageBar>
            )}
            {(parse.unknown.length > 0 || parse.duplicates.length > 0) && (
              <details className={styles.muted} style={{ marginTop: 8 }}>
                <summary>
                  학생을 찾지 못한 응답 {parse.unknown.length}건 · 같은 학생이 다시 낸 응답 {parse.duplicates.length}건(마지막 것만 셈)
                </summary>
                <ul>
                  {parse.unknown.slice(0, 50).map((r) => (
                    <li key={`u${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.who}
                    </li>
                  ))}
                  {parse.duplicates.slice(0, 50).map((r) => (
                    <li key={`d${r.line}`}>
                      엑셀 {r.line}번째 줄: {r.who} (앞선 응답)
                    </li>
                  ))}
                </ul>
                <p>
                  선생님 응답이나 학교 밖 계정은 학생을 찾지 못합니다. 이런 응답은 <b>반별 응답 현황 엑셀</b>의 &lsquo;확인 못 한 응답&rsquo; 시트에 따로 모입니다.
                </p>
              </details>
            )}
          </div>

          <div className={styles.section}>
            <div className={styles.sectionTitle}>
              <span className={styles.badge}>1</span> 반별 응답
            </div>
            <div className={styles.row} style={{ alignItems: 'center', marginBottom: 8 }}>
              <span className={styles.muted}>대상 학년(응답이 없는 반도 미응답으로 셉니다):</span>
              <div style={{ display: 'flex', gap: 16 }}>
                {GRADES.map((g) => (
                  <Checkbox
                    key={g}
                    label={`${g}학년`}
                    checked={grades.indexOf(g) >= 0}
                    disabled={!!busy}
                    onChange={(_, v) => setGrades(v ? [...grades, g].sort() : grades.filter((x) => x !== g))}
                  />
                ))}
              </div>
            </div>
            <div className={styles.tableWrap}>
              <table className={styles.table}>
                <thead>
                  <tr>
                    <th>
                      <Checkbox ariaLabel="모든 반" checked={off.length === 0} disabled={!!busy} onChange={(_, v) => toggleAll(!!v)} />
                    </th>
                    <th>반</th>
                    <th>담임</th>
                    <th>응답</th>
                    <th>미응답 학생</th>
                    {Object.keys(sent).length > 0 && <th>결과</th>}
                  </tr>
                </thead>
                <tbody>
                  {list.map((s) => {
                    const k = classKey(s.grade, s.cls);
                    const r = sent[k];
                    const n = s.responses.length;
                    return (
                      <tr key={k} className={r && r.error ? (styles as unknown as Record<string, string>).bad : undefined}>
                        <td>
                          <Checkbox
                            ariaLabel={`${s.grade}학년 ${s.cls}반 보내기`}
                            checked={off.indexOf(k) < 0}
                            disabled={!!busy}
                            onChange={(_, v) => setOff(v ? off.filter((x) => x !== k) : [...off, k])}
                          />
                        </td>
                        <td style={{ whiteSpace: 'nowrap' }}>
                          <b>
                            {s.grade}-{s.cls}
                          </b>
                        </td>
                        <td style={{ whiteSpace: 'nowrap' }}>{s.teacher ? s.teacher.teacherName : <span className={styles.muted}>명단에 없음</span>}</td>
                        <td style={{ whiteSpace: 'nowrap', minWidth: 110 }}>
                          {n}/{s.total} <span className={styles.muted}>({pct(n, s.total)}%)</span>
                          <span className={styles.circBar} style={{ display: 'block' }}>
                            <span style={{ width: `${pct(n, s.total)}%` }} />
                          </span>
                        </td>
                        <td style={{ fontSize: 12.5 }}>{s.missing.length ? missingText(s.missing, 15) : <span className={styles.okText}>모두 응답</span>}</td>
                        {Object.keys(sent).length > 0 && (
                          <td style={{ whiteSpace: 'nowrap', fontSize: 12.5 }}>
                            {r ? (
                              <>
                                {r.fileUrl && (
                                  <a href={r.fileUrl} target="_blank" rel="noreferrer">
                                    파일
                                  </a>
                                )}
                                {r.chat === 'ok' && ' · 💬 보냄'}
                                {r.chat === 'self' && ' · 내 반'}
                                {r.error && <div style={{ color: 'var(--rs-bad)' }}>{r.error}</div>}
                              </>
                            ) : (
                              <span className={styles.muted}>-</span>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
            <div className={styles.row} style={{ marginTop: 10 }}>
              <DefaultButton text="반별 응답 현황 엑셀 받기" iconProps={{ iconName: 'ExcelDocument' }} disabled={!!busy} onClick={() => downloadSummary().catch((e: Error) => setError(e.message))} />
            </div>
          </div>

          <div className={styles.section}>
            <div className={styles.sectionTitle}>
              <span className={styles.badge}>2</span> 담임 선생님께 보내기
            </div>
            <div className={styles.row}>
              <TextField label="설문 이름(반 폴더·파일 이름)" value={title} onChange={(_, v) => setTitle(v || '')} disabled={!!busy} required styles={{ root: { minWidth: 280, flex: 1 } }} />
            </div>
            <TextField label="덧붙일 말(선택)" multiline autoAdjustHeight value={note} onChange={(_, v) => setNote(v || '')} disabled={!!busy} placeholder="예: 미응답 학생은 금요일까지 응답하도록 안내 부탁드립니다." />
            <Checkbox label="채팅에 미응답 학생 이름 넣기" checked={withMissing} onChange={(_, v) => setWithMissing(!!v)} disabled={!!busy} styles={{ root: { marginTop: 10 } }} />
            <div className={styles.row} style={{ marginTop: 12, alignItems: 'center' }}>
              <PrimaryButton
                text={`${chosen.length}개 반 저장하고 보내기`}
                iconProps={{ iconName: 'Send' }}
                disabled={!!busy || !chosen.length || !title.trim()}
                onClick={() => send().catch((e: Error) => {
                  setBusy(undefined);
                  setError(e.message);
                })}
              />
              <span className={styles.muted}>담임 선생님께 선생님 이름으로 1:1 채팅이 갑니다.</span>
            </div>
            {log.length > 0 && (
              <div className={styles.log}>
                {log.map((l, i) => (
                  <div key={i} className={(styles as unknown as Record<string, string>)[l.level] || ''}>
                    {l.text}
                  </div>
                ))}
              </div>
            )}
          </div>
        </>
      )}
      {confirmEl}
    </div>
  );
}

function Stat(p: { icon: string; value: string; label: string }): React.ReactElement {
  return (
    <div className={styles.stat}>
      <span className={styles.statIcon}>{p.icon}</span>
      <div>
        <div className={styles.statValue}>{p.value}</div>
        <div className={styles.muted}>{p.label}</div>
      </div>
    </div>
  );
}
