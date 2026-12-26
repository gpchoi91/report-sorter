import * as React from 'react';
import { ChoiceGroup, DefaultButton, Dropdown, MessageBar, MessageBarType, PrimaryButton, Spinner, SpinnerSize, TextField } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { useLeaveGuard } from './useLeaveGuard';
import { Graph, friendlyError } from '../services/graph';
import { FILE_LABEL, IAppData } from '../services/config';
import { currentSchoolYear } from '../services/classify';
import { IClubData, IClubSave, clubSaveCountText, clubSaveCounts, clubSaveText, clubSaveTone, editClubs, readClubs } from '../services/myClassStore';
import { IRosterYearData, clubRosterOf, rosterYearFor } from '../services/clubRoster';
import { rosterRecordYearOf } from '../services/myClass';
import { CLUB_MODE_TEXT, ClubMode, IClubDirEntry, IClubEdit, IClubEditChange, canonicalClub, cleanClubs, clubChangeText, clubDirectory } from '../services/clubEdit';
import { audit } from '../services/audit';
import { ConfirmRun } from './M365Parts';

/**
 * 동아리를 적는 학년도(우리 반 화면과 같은 학년도: 새 학년도 바꾸기 전 3월이면 지난 학년도).
 * prefixes: 동아리를 적을 계정의 주소 앞자리. 모두 명단 다음 학년도 것(예: 명단은 2026인데 '27_새학번')이면 다음 학년도 편성에 둔다:
 * 새 학번으로 지난 명단에 적으면 다른 학생 칸이 되고, 다음 학년도 편성은 명단을 바꿀 때 '학생' 시트에 채워진다
 */
export function clubYearOf(app: IRosterYearData, prefixes: string[] = []): number {
  const year = rosterRecordYearOf(rosterYearFor(app));
  return prefixes.length && prefixes.every((p) => p !== '' && Number(p) === (year + 1) % 100) ? year + 1 : year;
}

export interface IClubDir {
  year: number;
  data?: IClubData;
  dir: IClubDirEntry[];
  err?: string;
  loading: boolean;
  reload: () => void;
}

/**
 * 동아리를 적는 곳(알림 글): 지금 명단 학년도면 학생 통합 자료 '학생' 시트 동아리 칸(학생 줄이 아직 없으면 대기),
 * 다른 학년도면 앱 설정 폴더 그 학년도 학생 동아리 편성 파일
 */
export function clubPlaceText(c: Pick<IClubDir, 'year' | 'data'>): string {
  if (c.data && !c.data.roster) return `앱 설정 폴더의 ${c.year}학년도 학생 동아리 편성`;
  return `${FILE_LABEL.roster} '학생' 시트 동아리 칸(학생 줄이 아직 없는 학생은 대기)`;
}

/** 동아리 목록·학생 편성 읽기(계정 화면의 동아리 칸에서 함께 씀) */
export function useClubDir(graph: Graph | undefined, app: IAppData | undefined, prefixes?: string[]): IClubDir {
  const year = app ? clubYearOf(app, prefixes) : currentSchoolYear();
  const [data, setData] = React.useState<IClubData | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [loading, setLoading] = React.useState(false);
  const [n, setN] = React.useState(0);
  React.useEffect(() => {
    if (!graph || !app) return;
    let live = true;
    setLoading(true);
    setErr(undefined);
    // 동아리를 고치는 화면: 대기 중인 동아리 가운데 학생 줄이 생긴 것을 동아리 칸에 넣는다
    readClubs(graph, app.settingsLoc, year, clubRosterOf(graph, app), { applyPending: true })
      .then(
        (d) => live && setData(d),
        (e) => live && setErr(`동아리 목록을 읽지 못했습니다. ${friendlyError(e)}`)
      )
      .catch(() => undefined)
      .then(() => live && setLoading(false))
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, app && app.settingsLoc, year, n]);
  const dir = React.useMemo(() => (data ? clubDirectory(data.dir, data.members) : []), [data]);
  return { year, data, dir, err, loading, reload: () => setN((x) => x + 1) };
}

/** 동아리 이름 한 줄 설명(담당 교사·수업 위치, 목록에 없으면 새 동아리) */
export function clubHint(dir: IClubDirEntry[], club: string): string {
  const c = canonicalClub(dir, club);
  if (!c.known) return `${c.club}: 동아리 목록에 없는 이름이라 목록에 새 줄로 더합니다(담당 교사·수업 위치는 동아리 목록에서 채움)`;
  const t = c.teachers.map((x) => x.name).filter((x) => !!x);
  return `${c.club}: ${t.length ? `담당 ${t.join(', ')}` : '담당 교사 없음'}${c.place ? ` · ${c.place}` : ''}`;
}

/**
 * 동아리 적는 칸: 쉼표로 여러 개, 아래에서 목록 동아리를 골라 넣을 수 있고
 * 적은 동아리마다 담당 교사(동아리 목록에서 저절로)를 보여 준다
 */
export function ClubInput(p: { label?: string; value: string; onChange: (v: string) => void; dir: IClubDirEntry[]; disabled?: boolean; compact?: boolean }): React.ReactElement {
  const picked = cleanClubs([p.value]);
  const listed = p.dir.filter((d) => d.listed);
  return (
    <div>
      <TextField
        label={p.label}
        ariaLabel={p.label || '동아리'}
        value={p.value}
        placeholder={listed.length ? '동아리 이름(여러 개면 쉼표로)' : '동아리 이름'}
        onChange={(_, v) => p.onChange(v || '')}
        disabled={p.disabled}
        styles={{ root: { minWidth: p.compact ? 120 : 200 } }}
      />
      {listed.length > 0 && (
        <Dropdown
          ariaLabel="동아리 목록에서 고르기"
          placeholder="목록에서 고르기"
          selectedKey={null}
          options={listed.map((d) => ({ key: d.club, text: `${d.club}${d.teachers.length ? ` (${d.teachers.map((t) => t.name).join(', ')})` : ''}` }))}
          onChange={(_, o) => o && p.onChange(cleanClubs(picked.concat([String(o.key)])).join(', '))}
          disabled={p.disabled}
          styles={{ root: { marginTop: 4, minWidth: p.compact ? 120 : 200 }, dropdownItemsWrapper: { maxHeight: 300 } }}
        />
      )}
      {picked.map((c) => (
        <div key={c} className={canonicalClub(p.dir, c).known ? styles.muted : styles.mcWarn} style={{ fontSize: 12 }}>
          {clubHint(p.dir, c)}
        </div>
      ))}
    </div>
  );
}

/** 계정 표시 이름에서 학생 이름만('[2학년 1반 3번]홍길동', '20103 홍길동' → '홍길동') */
export function plainStudentName(display: string): string {
  return String(display || '')
    .replace(/^\s*\[[^\]]*\]\s*/, '')
    .replace(/^\s*\d{5}\s+/, '')
    .trim();
}

/**
 * 계정 바꾸기 › 🎨 동아리: 고른 학생 계정의 동아리를 넣기·빼기·이것으로 바꾸기.
 * 동아리 칸(또는 대기)만 바꾸고(계정 자체는 그대로), 담당 교사는 동아리 목록에서 저절로 맞춰진다.
 */
export function ClubEditBox(p: { graph: Graph; app: IAppData; students: { id: string; name: string; yy?: string }[]; disabled?: boolean; onBusy?: (b: boolean) => void }): React.ReactElement {
  const clubs = useClubDir(p.graph, p.app, p.students.map((s) => s.yy || ''));
  const [mode, setMode] = React.useState<ClubMode>('add');
  const [value, setValue] = React.useState('');
  const [preview, setPreview] = React.useState<({ sig: string; changes: IClubEditChange[]; newClubs: string[] } & IClubSave) | undefined>();
  const [busy, setBusy] = React.useState(false);
  useLeaveGuard(busy);
  const [ask, setAsk] = React.useState(false);
  const [bar, setBar] = React.useState<{ tone: 'success' | 'warning' | 'error'; text: string } | undefined>();
  const want = cleanClubs([value]);
  const edits: IClubEdit[] = p.students.map((s) => ({ id: s.id, name: s.name, mode, clubs: want }));
  const sig = JSON.stringify(edits);
  const shown = preview && preview.sig === sig ? preview : undefined;
  const work = !!shown && shown.changes.some((c) => c.kind === 'add' || c.kind === 'update');
  const needClub = mode !== 'remove' && !want.length;
  const run = async (dry: boolean): Promise<void> => {
    setBusy(true);
    if (p.onBusy) p.onBusy(true);
    setBar(undefined);
    setAsk(false);
    try {
      const r = await editClubs(p.graph, p.app.settingsLoc, clubs.year, edits, clubRosterOf(p.graph, p.app), dry);
      if (dry) setPreview({ sig, changes: r.changes, newClubs: r.newClubs, pending: r.pending, skipped: r.skipped, dupIds: r.dupIds });
      else {
        setPreview(undefined);
        const n = r.changes.filter((c) => c.kind === 'add' || c.kind === 'update').length;
        const extra = clubSaveText(r);
        // 넣거나 바꾼 학번만 센다(빼기만 한 학생은 칸을 비운 것)
        const ids = r.changes.filter((c) => c.kind === 'add' || c.kind === 'update').map((c) => c.id);
        const cnt = clubSaveCounts(r, ids);
        const tone = r.saved ? (mode === 'remove' ? (r.skipped.length ? 'error' : 'success') : clubSaveTone(cnt)) : 'warning';
        setBar({
          tone,
          text: r.saved
            ? `학생 ${n}명의 동아리를 바꿨습니다(${mode === 'remove' ? `뺌 ${n}명` : clubSaveCountText(cnt)})${r.newClubs.length ? `(동아리 목록에 새로 더함: ${r.newClubs.join(', ')})` : ''}. 우리 반·내보내기·피클에 바로 반영됩니다.${
                extra.length ? ` ${extra.join(' ')}` : ''
              }`
            : '바뀌는 학생이 없어 저장하지 않았습니다.'
        });
        // 모두 칸에 적었을 때만 입력을 비운다(대기·못 넣음이 있으면 그대로 두어 고쳐 다시 하게)
        if (tone === 'success') setValue('');
        audit('m365', '계정 바꾸기 동아리', n, CLUB_MODE_TEXT[mode]);
        clubs.reload();
      }
    } catch (e) {
      setBar({ tone: 'error', text: `동아리를 ${dry ? '미리 보지' : '바꾸지'} 못했습니다. ${friendlyError(e)}` });
    } finally {
      setBusy(false);
      if (p.onBusy) p.onBusy(false);
    }
  };
  const off = p.disabled || busy;
  return (
    <div>
      <div className={styles.muted} style={{ fontSize: 12, wordBreak: 'keep-all' }}>
        {clubs.year}학년도 동아리를 {clubPlaceText(clubs)}에 적습니다(학생 계정 {p.students.length}명). 계정 미리 보기·실행과 따로 저장됩니다.
      </div>
      {!p.students.length ? (
        <div className={styles.mcWarn}>고른 계정 가운데 학생 계정(학번 주소)이 없습니다.</div>
      ) : (
        <>
          <ChoiceGroup
            selectedKey={mode}
            disabled={off}
            options={(['add', 'remove', 'set'] as ClubMode[]).map((k) => ({ key: k, text: CLUB_MODE_TEXT[k] }))}
            onChange={(_, o) => o && setMode(o.key as ClubMode)}
            styles={{ flexContainer: { display: 'flex', gap: 12, flexWrap: 'wrap' } }}
          />
          <ClubInput value={value} onChange={setValue} dir={clubs.dir} disabled={off} />
          {mode === 'remove' && !want.length && <div className={styles.muted} style={{ fontSize: 12 }}>비워 두면 고른 학생의 동아리를 모두 뺍니다.</div>}
          {mode === 'set' && !want.length && <div className={styles.muted} style={{ fontSize: 12 }}>바꿀 동아리를 적어 주세요(모두 빼려면 &apos;빼기&apos;).</div>}
          <div style={{ marginTop: 6, display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <DefaultButton text="동아리 미리 보기" disabled={off || needClub} onClick={() => run(true).catch(() => undefined)} />
            <PrimaryButton text="동아리 저장" disabled={off || !work} onClick={() => setAsk(true)} />
          </div>
          {busy && <Spinner size={SpinnerSize.small} label="동아리 파일을 읽는 중…" labelPosition="right" style={{ justifyContent: 'flex-start', marginTop: 6 }} />}
          {shown && (
            <ul style={{ margin: '6px 0', paddingLeft: 20, fontSize: 13 }}>
              {shown.changes.map((c, i) => (
                <li key={i} className={c.kind === 'same' ? styles.muted : c.kind === 'conflict' ? styles.mcErr : undefined}>
                  {clubChangeText(c)}
                </li>
              ))}
            </ul>
          )}
          {shown && !work && <div className={styles.muted}>바뀌는 학생이 없습니다.</div>}
          {shown &&
            clubSaveText(shown).map((t, i) => (
              <div key={i} className={styles.mcWarn} style={{ fontSize: 12 }}>
                {t}
              </div>
            ))}
          {ask && shown && (
            <ConfirmRun
              title="동아리를 저장할까요?"
              lines={[
                `학생 ${shown.changes.filter((c) => c.kind === 'add' || c.kind === 'update').length}명의 동아리를 ${CLUB_MODE_TEXT[mode]}합니다.`,
                ...(shown.newClubs.length ? [`동아리 목록에 없는 ${shown.newClubs.join(', ')}은(는) 목록에 새 줄로 더합니다(담당 교사는 나중에 채움).`] : [])
              ]}
              okText="저장"
              onOk={() => run(false).catch(() => undefined)}
              onDismiss={() => setAsk(false)}
            />
          )}
        </>
      )}
      {clubs.err && <div className={styles.mcWarn}>⚠ {clubs.err}</div>}
      {clubs.data &&
        clubs.data.warnings
          .filter((w) => w.indexOf('대기') >= 0)
          .map((w, i) => (
            <div key={i} className={styles.muted} style={{ fontSize: 12 }}>
              {w}
            </div>
          ))}
      {bar && (
        <MessageBar
          messageBarType={bar.tone === 'success' ? MessageBarType.success : bar.tone === 'warning' ? MessageBarType.warning : MessageBarType.error}
          isMultiline onDismiss={() => setBar(undefined)} styles={{ root: { marginTop: 6 } }}>
          {bar.text}
        </MessageBar>
      )}
    </div>
  );
}
