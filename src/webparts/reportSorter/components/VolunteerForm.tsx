import * as React from 'react';
import { MessageBar, MessageBarType, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { friendlyError } from '../services/graph';
import { maybeAskText } from '../services/limits';
import { audit } from '../services/audit';
import { IStudent, toStudentId } from '../services/classify';
import { isoDate } from '../services/dates';
import {
  IVol,
  VOL_AREAS,
  addStudents,
  blankVol,
  endOf,
  hoursOf,
  clsLabel,
  clsOf,
  missingOf,
  newVolId,
  okHours,
  readHours,
  saveBlock,
  shortDate,
  sortCls,
  spreadHours,
  studentDiff,
  tidyHours,
  toTell,
  uniq,
  warnsOf
} from '../services/volunteer';
import { CertPicks, CertReadError, ICertFile, ICertMatch, ICertRead, certSkips, certStudents, interpretCert, isCertFile, matchPeople, mergeCert, readCertFile, undecided } from '../services/volunteerCert';
import { ITellResult } from '../services/volunteerStore';
import { VolunteerStudents } from './VolunteerStudents';
import { CertDrop, CertMatches } from './VolunteerCertPanel';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';
import { IVolCtx } from './useVolunteer';

/** 저장한 결과(부른 화면이 알려 준다) */
export interface IVolDone {
  vol: IVol;
  fixed: boolean;
  tells: ITellResult[];
  /** 저장 없이 담임께 알리기만 했을 때 */
  told?: boolean;
  /** 저장은 됐지만 하지 못한 것 */
  bad: string[];
}

const fileNames = (l: File[]): string => l[0].name + (l.length > 1 ? ` 외 ${l.length - 1}개` : '');
/** 확인서 파일만 보관하지 못했을 때 다시 올리는 곳(활동 상태마다 단추 이름이 다름, R3I-8) */
const certAgain = (fixed: boolean, own?: string): string =>
  own
    ? "우리 반 › 봉사활동에서 그 활동의 '고치기·확인서 올리기'를 눌러 다시 올려 주세요."
    : fixed
      ? "'내가 기록한 활동'에서 그 활동의 '반별로 보기'를 누르면 나오는 '고친 확인서 다시 올리기'로 다시 올려 주세요."
      : "'내가 기록한 활동'에서 그 활동의 '확인서 올려 채우기'로 다시 올려 주세요.";
/** 채팅은 갔는데 보낸 기록을 못 적은 반 */
export const unsavedText = (l: string[]): string => `${l.map(clsLabel).join(', ')} 담임 선생님께는 채팅이 갔지만 보낸 기록을 적지 못했습니다. 나중에 ‘알리지 않은 반’으로 보여도 다시 보내지 않으셔도 됩니다.`;

type Mode = 'all' | 'names' | 'cert' | 'neis';
const MODES: { key: Mode; title: string; sub: string }[] = [
  { key: 'all', title: '다 정해졌어요', sub: '기간·시간·내용까지 지금 모두 적습니다.' },
  { key: 'names', title: '이름과 학생만 정해졌어요', sub: '나머지는 비워 두고, 나중에 확인서로 채웁니다.' },
  { key: 'cert', title: '활동이 끝나 확인서가 있어요', sub: '확인서를 올려 한 번에 채웁니다.' }
];
const NEIS_MODE: (typeof MODES)[0] = { key: 'neis', title: '나이스에서 받은 엑셀이 있어요', sub: '나이스에 이미 넣은 봉사를 활동과 학생까지 한 번에 채웁니다.' };

interface ICertState {
  files: File[];
  read?: ICertRead;
  doc?: ICertFile;
  matches: ICertMatch[];
  picks: CertPicks;
  filled: string[];
  differ: ReturnType<typeof mergeCert>['differ'];
  note?: string;
  /** 확인서를 읽기 전 활동(되돌리기, 확인서에 없는 학생 알리기) */
  before: IVol;
  beforeH: string;
  /** 우리 반 활동: 확인서에 있던 다른 반 학생 수 */
  other: number;
  /** 읽지 못한 쪽(그 쪽 학생은 명단에 없음) */
  skips?: string[];
  /** 읽지 못한 까닭(파일은 보관함) */
  err?: string;
}

interface IProps {
  v: IVolCtx;
  /** 고칠 활동(없으면 새로) */
  base?: IVol;
  /** 우리 반 활동이면 그 반 */
  own?: string;
  /** 확인서 올리는 칸을 먼저 보일지 */
  cert?: boolean;
  /** 지난 활동 명단·같은 이름 안내에 쓸 올해 활동들 */
  vols: IVol[];
  /** 고를 수 있는 학생(없으면 학생 통합 자료). 우리 반 활동은 전입생까지 든 우리 반 명단 */
  people?: IStudent[];
  /** 우리 반 활동 추가: '나이스에서 받은 엑셀이 있어요'를 고르면 보일 화면 */
  neis?: React.ReactElement;
  /** 그 화면이 저장하는 중(이 화면의 단추를 끈다) */
  hold?: boolean;
  /** 처음부터 그 화면으로 */
  neisFirst?: boolean;
  /** 저장하면 함께 사라질 것(읽어 둔 엑셀)이 있으면 먼저 묻는다. 저장해도 되면 true */
  beforeSave?: () => Promise<boolean>;
  /** 저장·알리기가 시작되고 끝날 때(부른 화면이 다른 단추를 끈다) */
  onBusy?: (on: boolean) => void;
  onDone: (r: IVolDone) => void;
  onCancel?: () => void;
}

/** 봉사활동 적기: 새로 기록·고치기·확인서로 채우기·우리 반 활동 추가가 모두 이 화면 */
export function VolunteerForm(p: IProps): React.ReactElement {
  const { v, own } = p;
  // 열 때의 활동을 붙잡아 둔다: 적는 사이 목록이 새로 읽혀도 다른 분이 고친 것을 모르고 덮지 않게
  const [base] = React.useState(p.base);
  const roster = p.people || v.data.students;
  const by = { name: v.me.name, email: v.me.emails[0] || '' };
  const [draft, setDraft] = React.useState<IVol>(() => base || { ...blankVol(by, own), id: newVolId() });
  const [hText, setHText] = React.useState(base && base.hours !== undefined ? String(base.hours) : '');
  const [mode, setMode] = React.useState<Mode>(p.cert ? 'cert' : p.neis && p.neisFirst ? 'neis' : 'all');
  const [cert, setCert] = React.useState<ICertState | undefined>();
  const [reading, setReading] = React.useState<string | undefined>();
  const [busy, setBusy] = React.useState<string | undefined>();
  const [err, setErr] = React.useState<string | undefined>();
  const [tellWant, setTellOn] = React.useState(true);
  const tellOn = tellWant && !v.tellOff;
  const [ask, askEl] = useConfirm();
  const alive = React.useRef(true);
  React.useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
    };
  }, []);
  const start = React.useRef(JSON.stringify(draft));
  const dirty = JSON.stringify(draft) !== start.current || !!cert;
  useLeaveGuard(busy ? 'busy' : dirty && 'dirty', base ? base.id : 'new');
  const onBusy = p.onBusy;
  React.useEffect(() => {
    if (!onBusy || !busy) return undefined;
    onBusy(true);
    return () => onBusy(false);
  }, [!!busy]);
  const off = !!busy || !!reading || !!p.hold;
  const set = (o: Partial<IVol>): void => {
    setErr(undefined);
    setDraft((d) => ({ ...d, ...o }));
  };

  const miss = missingOf(draft);
  const warns = warnsOf(draft, v.year);
  const left = cert ? undecided(cert.matches, cert.picks) : 0;
  const classes = sortCls(uniq(draft.students.map((s) => clsOf(s.id))));
  const twin = p.vols.filter((x) => x.id !== draft.id && !x.single && draft.name.trim() && x.name.trim() === draft.name.trim())[0];

  // ---------------------------------------------------------------- 확인서

  const readCert = async (files: File[]): Promise<void> => {
    if (files.some((f) => !isCertFile(f.name))) {
      setErr('확인서는 hwp, hwpx, pdf, 사진(jpg, png) 파일로 올려 주세요.');
      return;
    }
    setErr(undefined);
    setReading('확인서를 읽는 중...');
    const before = draft;
    const none: ICertState = { files, beforeH: hText, matches: [], picks: {}, filled: [], differ: [], before, other: 0 };
    try {
      const doc: ICertFile = { pages: [] } as unknown as ICertFile;
      // 사진 여러 장은 이름 순서대로 이어 읽는다
      const skips: string[] = [];
      const order = files.slice().sort((a, b) => a.name.localeCompare(b.name, 'ko', { numeric: true }));
      for (let i = 0; i < order.length; i++) {
        const one = await readCertFile(order[i], (s) => alive.current && setReading(order.length > 1 ? `${i + 1}/${order.length}장 · ${s}` : s));
        doc.pages = doc.pages.concat(one.pages);
        doc.ocr = doc.ocr || one.ocr;
        certSkips(one, order.length > 1 ? order[i].name : undefined).forEach((t) => skips.push(t));
      }
      if (!alive.current) return;
      const read = interpretCert(doc.pages);
      if (!read.people.length && !read.from && !read.what) {
        setCert({ ...none, doc, err: '표는 찾았지만 활동 내용을 알아보지 못했습니다. 아래에 직접 적어 주세요.' });
        return;
      }
      // 우리 반 활동에 여러 반 확인서를 올렸을 때: 다른 반 학생도 명단에서 찾아야 우리 반 학생으로 잘못 맞추지 않는다
      const wide = own ? roster.concat(v.data.students.filter((x) => clsOf(toStudentId(x)) !== own)) : roster;
      const found = matchPeople(read.people, wide);
      // 우리 반 활동이면 다른 반 학생은 뺀다(확인할 줄의 후보도 우리 반만)
      const out = (m: ICertMatch): boolean => !!own && !!m.student && clsOf(toStudentId(m.student)) !== own;
      const away = (m: ICertMatch): boolean => !!own && !!m.p.g && !!m.p.cls && `${m.p.g}-${m.p.cls}` !== own && (!m.student || out(m));
      const matches = found.filter((m) => !(out(m) && m.kind !== 'ask') && !away(m)).map((m) => (out(m) ? { ...m, student: undefined } : m));
      const list = certStudents(matches, {}, roster);
      const start0 = base || mode !== 'cert' || draft.place !== blankVol(by).place ? draft : { ...draft, place: '' };
      const m = mergeCert(start0, read, list, false);
      const vol = m.vol.place ? m.vol : { ...m.vol, place: draft.place };
      setDraft({ ...vol, name: vol.name || read.title || '' });
      setHText(vol.hours !== undefined ? String(vol.hours) : '');
      setCert({ files, read, doc, matches, picks: {}, filled: m.filled, differ: m.differ, note: m.note, before, beforeH: hText, other: found.length - matches.length, skips });
    } catch (e) {
      if (!alive.current) return;
      setCert({ ...none, err: e instanceof CertReadError ? e.message : `확인서를 읽지 못했습니다. ${friendlyError(e)}` });
    } finally {
      if (alive.current) setReading(undefined);
    }
  };

  /** 확인할 줄 하나를 정하면 그 학생을 넣거나 뺀다(손으로 고른 다른 학생은 그대로) */
  const pick = (i: number, id: string | undefined): void => {
    if (!cert) return;
    const old = cert.picks[i];
    const picks = { ...cert.picks };
    if (id === undefined) delete picks[i];
    else picks[i] = id;
    const stay = certStudents(cert.matches, picks, roster);
    const s = id ? roster.filter((x) => toStudentId(x) === id)[0] : undefined;
    const h = cert.matches[i].p.h;
    // 다른 학생은 시간이 적혀 있는데 이 줄만 빈칸이면, 모두 같은 시간으로 넣지 않고 이 학생 시간만 비워 둔다
    const blank = !!s && !okHours(h) && cert.matches.some((m) => okHours(m.p.h)) && !cert.before.students.some((x) => x.id === id);
    const d = blank ? spreadHours(draft) : draft;
    let list = d.students;
    if (old) {
      // 다시 정하기: 확인서를 읽기 전(또는 다른 줄로 이미 들어온) 때의 시간으로 되돌리고, 없던 학생이면 뺀다
      const was = stay.filter((x) => x.id === old)[0];
      const b4 = cert.before.students.filter((x) => x.id === old)[0];
      const h0 = was ? was.h : b4 && hoursOf(cert.before, b4);
      list = was || b4 ? list.map((x) => (x.id === old ? { id: x.id, name: x.name, ...(h0 !== undefined ? { h: h0 } : {}) } : x)) : list.filter((x) => x.id !== old);
    }
    if (s) list = addStudents(list, [{ id: id!, name: s.name, ...(okHours(h) ? { h } : {}) }]);
    setCert({ ...cert, picks });
    const next = tidyHours({ ...d, students: list });
    if (d !== draft || next.hours !== draft.hours) setHText(next.hours === undefined ? '' : String(next.hours));
    setErr(undefined);
    setDraft(next);
  };

  const missingInCert = cert && cert.read && cert.read.people.length && cert.before.students.length ? studentDiff(cert.before.students, certStudents(cert.matches, cert.picks, roster)).gone.filter((s) => draft.students.some((x) => x.id === s.id)) : [];
  const pickRoster = React.useMemo(() => (own ? roster.filter((x) => clsOf(toStudentId(x)) === own) : roster), [roster, own]);

  // 지난 명단은 내가 올린 활동에서(우리 반 활동이면 우리 반 것도)
  const past = React.useMemo(() => p.vols.filter((x) => x.id !== draft.id && !x.single && (!!x.own || v.me.emails.indexOf(x.by.email) >= 0)), [p.vols, draft.id, v.me]);

  // ---------------------------------------------------------------- 저장

  const save = async (o: { fix: boolean; tell: boolean }): Promise<void> => {
    const stop = saveBlock(draft);
    if (stop) return setErr(stop);
    if (o.fix && left) return setErr(`확인할 학생 ${left}명을 먼저 정해 주세요.`);
    if (p.beforeSave && !(await p.beforeSave())) return;
    // 앞 확인서에서 정하지 않은 학생에 이번 것을 더한다('모두 확인했습니다'를 눌러야 없어짐)
    const names = uniq((draft.look || []).concat(!cert ? [] : cert.matches.filter((m, i) => m.kind === 'ask' && cert.picks[i] === undefined).map((m) => `${m.p.g || '?'}-${m.p.cls || '?'} ${m.p.num || '?'}번 ${m.p.name || '(이름 못 읽음)'}${okHours(m.p.h) ? ` ${m.p.h}시간` : ''}`)));
    const vol = tidyHours({ ...draft, look: names.length ? names : undefined, name: draft.name.trim(), place: draft.place.trim(), what: draft.what.trim() });
    const now = new Date().toISOString();
    const next: IVol = {
      ...vol,
      at: vol.at || now,
      edited: { at: now, name: v.me.name },
      // 확정할 때 종료일자가 비어 있으면 하루 활동으로 적는다
      ...(o.fix || vol.fixedAt ? { to: vol.to || vol.from, fixedAt: vol.fixedAt || now } : {})
    };
    const targets = o.tell ? toTell(next) : [];
    const firm = o.fix && !vol.fixedAt;
    const lines: string[] = [];
    if (o.fix && !vol.fixedAt) lines.push(own ? `'${next.name}' 활동을 확정합니다. 바로 '나이스에 넣을 차례'로 갑니다.` : `'${next.name}' 활동을 확정합니다(${next.students.length}명, ${classes.length}개 반).`);
    if (firm && !next.students.every((s) => hoursOf(next, s) === hoursOf(next, next.students[0]))) {
      const by = uniq(next.students.map((s) => hoursOf(next, s)));
      lines.push(`• 시간: ${by.map((h) => `${h}시간 ${next.students.filter((s) => hoursOf(next, s) === h).length}명`).join(', ')}`);
    }
    if (firm && endOf(next) > isoDate()) lines.push(`• 종료일자(${shortDate(endOf(next), v.year)})가 아직 지나지 않았습니다. 끝나지 않은 활동이면 취소하고 저장만 해 두세요.`);
    if (names.length && !o.fix) lines.push(`• 확인하지 않은 학생 ${names.length}명은 아직 활동에 들어가지 않습니다: ${names.slice(0, 5).join(', ')}${names.length > 5 ? ' …' : ''}. 정할 때까지 확정할 수 없습니다.`);
    if (o.fix && !vol.to) lines.push(`• 종료일자가 비어 있어 하루 활동(${shortDate(vol.from)})으로 적습니다.`);
    warns.forEach((w) => lines.push(`• ${w}`));
    if (targets.length) lines.push(`• 담임 선생님 ${targets.length}개 반에 Teams 채팅을 한 통씩 보냅니다${v.me.classes.length ? '(내가 담임인 반은 빼고)' : ''}.`);
    const cut = v.store.maybeTold(next.id, targets);
    if (cut.length) lines.push(`• ⚠ ${maybeAskText(cut.map(clsLabel), ' 담임 선생님')}`);
    if (firm && !own && !o.tell) lines.push('• 담임 선생님께는 알리지 않습니다.');
    if (lines.length && !(await ask(lines.join('\n'), o.fix && !vol.fixedAt ? '확정하기' : '저장하기'))) return;
    const bad: string[] = [];
    let tells: ITellResult[] = [];
    setErr(undefined);
    try {
      let done = next;
      if (cert) {
        setBusy('확인서를 보관하는 중...');
        try {
          for (const f of cert.files) {
            const c = await v.store.uploadCert(next, f, v.data.homerooms);
            done = { ...done, certs: (done.certs || []).filter((x) => x.url !== c.url).concat([c]) };
          }
        } catch (e) {
          // 원본을 못 올려도 적은 내용은 저장한다
          bad.push(`확인서 파일을 보관하지 못했습니다(${friendlyError(e)}). ${certAgain(!!next.fixedAt, own)}`);
        }
      }
      setBusy('저장하는 중...');
      done = (await v.store.save(done, base)) || done;
      start.current = JSON.stringify(draft);
      audit('volunteer', done.fixedAt ? '봉사활동 확정' : '봉사활동 저장', done.students.length, own ? `${done.name} (${own})` : done.name);
      // 보낼 반은 저장된 내용으로 다시 센다(그사이 다른 창에서 알린 반은 빼고)
      const go = targets.length ? toTell(done) : [];
      if (go.length) {
        try {
          const r = await v.store.tell(done, go, { ...v.tell, onStatus: (s) => alive.current && setBusy(s) });
          tells = r.list;
          done = r.vol;
          if (r.unsaved.length) bad.push(unsavedText(r.unsaved));
        } catch (e) {
          bad.push(`담임 선생님께 알리다가 멈췄습니다(${friendlyError(e)}). '내가 기록한 활동'에서 다시 알려 주세요.`);
        }
      }
      if (done.fixedAt) {
        setBusy('반 폴더의 기록 엑셀을 만드는 중...');
        const list = own ? [own] : sortCls(uniq(done.students.concat(base && base.fixedAt ? base.students : []).map((s) => clsOf(s.id))));
        const books = await v.store.writeClassBooks(list, v.data.homerooms, done).catch((e) => [{ cls: '', why: friendlyError(e) }]);
        if (books.length) bad.push(`반 폴더의 기록 엑셀을 만들지 못한 반이 있습니다: ${books.map((b) => `${b.cls ? clsLabel(b.cls) : ''}(${b.why})`).join(', ')}. 앱의 기록은 저장됐고, 다음에 저장할 때 다시 만듭니다.`);
      }
      p.onDone({ vol: done, fixed: !!done.fixedAt, tells, bad });
    } catch (e) {
      if (alive.current) setErr(`저장하지 못했습니다. ${friendlyError(e)}`);
    } finally {
      if (alive.current) setBusy(undefined);
    }
  };

  const cancel = async (): Promise<void> => {
    if (dirty && !(await ask('적은 내용을 저장하지 않고 닫습니다.', '저장하지 않고 닫기', { cancelText: '계속 적기', safe: true }))) return;
    if (p.onCancel) p.onCancel();
  };

  // ---------------------------------------------------------------- 화면

  const firmLater = !!draft.from && endOf(draft) > isoDate();
  const badge = (key: string): React.ReactElement | undefined => (cert && cert.filled.indexOf(key) >= 0 ? <span className={styles.volTagOk}>채움</span> : undefined);
  const need = (key: string, empty: boolean): string => (empty ? (cert && !cert.err ? styles.volNeed : mode === 'names' && !base ? styles.volLater : '') : '') || '';
  const differ = (key: string): React.ReactElement | undefined => {
    const d = cert && cert.differ.filter((x) => x.key === key)[0];
    if (!d || String(draft[d.key] || '') === d.cert) return undefined;
    return (
      <span className={styles.volDiffer}>
        확인서에는 <b>{key === 'from' || key === 'to' ? shortDate(d.cert, v.year) : key === 'hours' ? `${d.cert}시간` : d.cert}</b>{' '}
        <button
          type="button"
          className={styles.linkBtn}
          disabled={off}
          onClick={() => {
            if (d.key === 'hours') {
              setHText(d.cert);
              set({ hours: Number(d.cert) });
            } else set({ [d.key]: d.cert });
          }}
        >
          확인서대로 바꾸기
        </button>
      </span>
    );
  };
  const image = cert && cert.doc && cert.doc.pages.filter((x) => x.image).length > 0;
  const later = mode === 'names' && !base ? '아직 모름' : '';
  // 엑셀 화면은 제 단추로 따로 저장한다(적던 내용은 그대로 남아 있다)
  const xl = mode === 'neis' && !!p.neis;
  // 한 번 열면 다른 것을 골라도 읽어 둔 엑셀이 남는다
  const [xlSeen, setXlSeen] = React.useState(xl);
  if (xl && !xlSeen) setXlSeen(true);
  const showRest = !xl && (mode !== 'cert' || !!base || !!cert);
  const showCert = !xl && (mode === 'cert' || !!p.cert || !!cert);

  return (
    <div className={styles.volForm}>
      {askEl}
      {!base && (
        <>
          <p className={styles.volAskLine}>지금 어디까지 정해졌나요?</p>
          <div className={`${styles.volModes} ${p.neis ? styles.volModes4 : ''}`} role="radiogroup" aria-label="지금 어디까지 정해졌나요?">
            {(p.neis ? MODES.concat([NEIS_MODE]) : MODES).map((m) => (
              <button key={m.key} type="button" role="radio" aria-checked={mode === m.key} className={mode === m.key ? styles.volModeOn : ''} disabled={off}
                onClick={() => {
                  setErr(undefined);
                  setMode(m.key);
                }}
              >
                <b>{m.title}</b>
                <span className={styles.muted}>{m.sub}</span>
              </button>
            ))}
          </div>
          {p.neis && xlSeen && <div hidden={!xl}>{p.neis}</div>}
        </>
      )}

      {showCert && (!cert || !!cert.err) && (
        <div className={styles.section}>
          <h4 className={styles.volStep}>📄 확인서 올리기</h4>
          <CertDrop busy={reading} disabled={!!busy} onFiles={readCert} />
          <p className={styles.muted}>파일은 이 화면 안에서만 읽고 밖으로 보내지 않습니다. 저장하면 원본이 학교 폴더에 보관됩니다.</p>
        </div>
      )}
      {showCert && cert && cert.err && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          <b>{fileNames(cert.files)}</b>: {cert.err} 파일은 저장할 때 함께 보관합니다.
        </MessageBar>
      )}
      {showCert && cert && !cert.err && (
        <div className={styles.section}>
          <div className={styles.volHead}>
            <h4 className={styles.volStep}>📄 확인서에서 읽은 내용</h4>
            <span className={styles.muted}>{fileNames(cert.files)}</span>
            <span className={styles.spacer} />
            <button
              type="button"
              className={styles.linkBtn}
              disabled={off}
              onClick={async () => {
                // 잘못 올린 확인서의 날짜·내용·시간이 남지 않게 통째로 되돌린다
                if (!(await ask('확인서를 읽기 전으로 되돌리고 다른 확인서를 올립니다. 읽은 뒤에 고친 내용도 함께 되돌아갑니다.', '되돌리고 다시 올리기'))) return;
                setDraft(cert.before);
                setHText(cert.beforeH);
                setCert(undefined);
              }}
            >
              다른 확인서 올리기
            </button>
          </div>
          <p className={styles.muted} style={{ marginTop: 0 }}>
            {cert.doc && cert.doc.ocr ? '그림에서 읽은 글이라 틀릴 수 있습니다. ' : ''}확인서와 아래 내용이 같은지 보고, 다른 곳만 고치면 됩니다. 단추를 누르기 전에는 저장하거나 보내지 않습니다.
          </p>
          <div className={image ? styles.volSplit : undefined}>
            {image && (
              <div className={styles.volPages}>
                {cert.doc!.pages.map((x, i) => x.image && (
                  <a key={i} href={x.image} download={`${cert.files[0].name.replace(/\.[^.]+$/, '')} ${i + 1}쪽.jpg`} title="눌러서 그림 받기">
                    <img src={x.image} alt={`확인서 ${i + 1}쪽`} />
                  </a>
                ))}
              </div>
            )}
            <div>
              {(cert.skips || []).length > 0 && (
                <MessageBar messageBarType={MessageBarType.severeWarning} isMultiline styles={{ root: { marginBottom: 8 } }}>
                  <b>읽지 못한 쪽이 있습니다.</b> {cert.skips!.join(' ')} 그 쪽에 학생이 있으면 아래 명단에 직접 넣어 주세요.
                </MessageBar>
              )}
              <CertMatches list={cert.matches} picks={cert.picks} roster={pickRoster} onPick={pick} disabled={off} />
              {cert.note && <p className={styles.volNote}>{cert.note}</p>}
              {cert.other > 0 && <p className={styles.muted}>다른 반 학생 {cert.other}명은 넣지 않았습니다(우리 반 활동).</p>}
              {missingInCert.length > 0 && (
                <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginTop: 8 } }}>
                  먼저 적어 둔 학생 가운데 확인서에 없는 학생이 {missingInCert.length}명 있습니다: {missingInCert.map((s) => `${clsOf(s.id)} ${s.name}`).join(', ')}{' '}
                  <button type="button" className={styles.linkBtn} disabled={off} onClick={() => set({ students: draft.students.filter((s) => !missingInCert.some((x) => x.id === s.id)) })}>
                    이 학생들 빼기
                  </button>
                </MessageBar>
              )}
            </div>
          </div>
        </div>
      )}

      {showRest && (
        <>
          <div className={styles.section}>
            <h4 className={styles.volStep}>
              <span>1</span> 활동 이름과 학생 <small className={styles.muted}>이 두 가지만 있으면 저장할 수 있습니다.</small>
            </h4>
            <div className={styles.volFields}>
              <label className={`${styles.volField} ${styles.volWide}`}>
                <span>활동 이름 * {!own && <small className={styles.muted}>폴더 이름이 됩니다</small>}</span>
                <input type="text" value={draft.name} maxLength={80} placeholder="예: 환경지킴이" disabled={off} onChange={(e) => set({ name: e.target.value })} />
              </label>
              <label className={styles.volField}>
                <span>{own ? '담임 선생님' : '담당 선생님'}</span>
                <input type="text" value={draft.by.name} readOnly disabled />
                {base && v.me.admin && !own && by.email && draft.by.email !== by.email && (
                  <button type="button" className={styles.linkBtn} disabled={off} onClick={() => set({ by })}>
                    담당을 나로 바꾸기
                  </button>
                )}
              </label>
            </div>
            {(draft.look || []).length > 0 && (
              <div className={styles.volNote}>
                확인서에 있었지만 정하지 않은 학생 {draft.look!.length}명: {draft.look!.join(', ')}. 아래 명단에 넣을 학생이면 넣고, 다 봤으면 눌러 주세요.{' '}
                <button type="button" className={styles.linkBtn} disabled={off} onClick={() => set({ look: undefined })}>
                  모두 확인했습니다
                </button>
              </div>
            )}
            {twin && (
              <p className={styles.volNote}>
                같은 이름의 활동이 이미 있습니다({twin.by.name} 선생님, {twin.students.length}명). 같은 활동이면 새로 만들지 말고 그 활동을 고쳐 주세요. 다른 활동이면 이름을 조금 다르게 적으면 헷갈리지 않습니다.
              </p>
            )}
            <VolunteerStudents roster={roster} value={draft.students} onChange={(students) => set({ students })} own={own} past={past} hours={okHours(draft.hours) ? draft.hours : undefined} disabled={off} />
          </div>

          <div className={styles.section}>
            <h4 className={styles.volStep}>
              <span>2</span> 나이스에 들어갈 내용 <small className={styles.muted}>{later ? '나중에 정해도 됩니다. 아는 칸만 적으세요.' : '모르는 칸은 비워 두고 저장할 수 있습니다.'}</small>
            </h4>
            <div className={styles.volFields}>
              <label className={`${styles.volField} ${need('from', !draft.from)}`}>
                <span>시작일자 {badge('from')}</span>
                <input type="date" value={draft.from} disabled={off} onChange={(e) => set({ from: e.target.value })} />
                {differ('from')}
              </label>
              <label className={`${styles.volField} ${need('to', !draft.to)}`}>
                <span>
                  종료일자 {badge('to')} <small className={styles.muted}>하루면 같은 날</small>
                </span>
                <input type="date" value={draft.to} min={draft.from || undefined} disabled={off} onChange={(e) => set({ to: e.target.value })} />
                {differ('to')}
              </label>
              <label className={`${styles.volField} ${styles.volNarrow} ${need('hours', miss.some((m) => m.indexOf('시간') === 0))}`}>
                <span>시간 {badge('hours')}</span>
                <input
                  type="text"
                  inputMode="numeric"
                  value={hText}
                  placeholder={later || (draft.students.some((s) => s.h !== undefined) ? '학생마다 다름' : '예: 4')}
                  disabled={off}
                  onChange={(e) => {
                    setHText(e.target.value);
                    set({ hours: readHours(e.target.value) });
                  }}
                />
                {differ('hours')}
                {draft.hours !== undefined && !okHours(draft.hours) && <span className={styles.badText}>정수로 적어 주세요(예: 4)</span>}
                {draft.students.some((s) => s.h !== undefined) && <small className={styles.muted}>위에서 시간을 따로 적은 학생은 그 시간을 씁니다.</small>}
              </label>
              <label className={styles.volField}>
                <span>학교/개인 구분</span>
                <select value={draft.kind} disabled={off} onChange={(e) => set({ kind: e.target.value === '개인' ? '개인' : '학교' })}>
                  <option value="학교">학교</option>
                  <option value="개인">개인</option>
                </select>
              </label>
              <label className={`${styles.volField} ${need('place', !draft.place.trim())}`}>
                <span>장소 또는 주관기관명 {badge('place')}</span>
                <input type="text" value={draft.place} maxLength={100} placeholder={later || '예: (학교)대진고등학교'} disabled={off} onChange={(e) => set({ place: e.target.value })} />
                {differ('place')}
              </label>
              <label className={styles.volField}>
                <span>
                  영역구분 <small className={styles.muted}>필요할 때만</small>
                </span>
                <select value={draft.area} disabled={off} onChange={(e) => set({ area: e.target.value })}>
                  <option value="">선택 안 함</option>
                  {VOL_AREAS.concat(draft.area && VOL_AREAS.indexOf(draft.area) < 0 ? [draft.area] : []).map((a) => (
                    <option key={a} value={a}>
                      {a}
                    </option>
                  ))}
                </select>
              </label>
              <label className={`${styles.volField} ${styles.volFull} ${need('what', !draft.what.trim())}`}>
                <span>
                  봉사활동내용 {badge('what')} <small className={styles.muted}>평가하는 말 없이 한 일만</small>
                </span>
                <input type="text" value={draft.what} maxLength={250} placeholder={later || '예: 학교 환경 보호 캠페인 활동, 학급 분리수거'} disabled={off} onChange={(e) => set({ what: e.target.value })} />
                {differ('what')}
              </label>
            </div>
            {warns.map((w) => (
              <p key={w} className={styles.volNote}>
                {w}
              </p>
            ))}
          </div>
        </>
      )}

      {err && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline onDismiss={() => setErr(undefined)}>
          {err}
        </MessageBar>
      )}
      {showRest && (
        <div className={styles.volFoot}>
          {busy ? (
            <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" />
          ) : own ? (
            <span className={styles.muted}>채팅은 가지 않습니다. 확정하면 바로 ‘나이스에 넣을 차례’에 들어갑니다.</span>
          ) : (
            <label className={styles.volCheck}>
              <input type="checkbox" checked={tellOn} disabled={off || !!v.tellOff} onChange={(e) => setTellOn(e.target.checked)} />
              담임 선생님께 Teams 채팅으로 알리기
            </label>
          )}
          <span className={styles.spacer} />
          {p.onCancel && (
            <button type="button" className={styles.folderBtn} disabled={off} onClick={() => cancel().catch(() => undefined)}>
              닫기
            </button>
          )}
          {draft.fixedAt ? (
            <button type="button" className={styles.volGo} disabled={off || miss.length > 0} onClick={() => save({ fix: true, tell: tellOn && !own })}>
              {own || !tellOn ? '저장하기' : '저장하고 바뀐 반 담임께 알리기'}
            </button>
          ) : (
            <>
              <button type="button" className={firmLater && !miss.length ? styles.volMain : styles.folderBtn} disabled={off} onClick={() => save({ fix: false, tell: tellOn && !own })}>
                {tellOn && !own && toTell(draft).length ? '저장하고 담임께 첫 안내 보내기' : miss.length ? '빈칸 두고 저장' : '저장만'}
              </button>
              <button type="button" className={firmLater ? styles.folderBtn : styles.volGo} disabled={off || miss.length > 0 || left > 0} onClick={() => save({ fix: true, tell: tellOn && !own })}>
                {own || !tellOn ? '확정하기' : classes.length ? `확정하고 담임 ${classes.length}개 반에 알리기` : '확정하고 담임께 알리기'}
              </button>
            </>
          )}
        </div>
      )}
      {showRest && !own && v.tellOff && <p className={styles.volNote}>{v.tellOff}</p>}
      {showRest && firmLater && !draft.fixedAt && !miss.length && !left && <p className={styles.muted}>종료일자가 아직 지나지 않았습니다. 지금은 저장만 해 두고, 활동이 끝나면 ‘{own ? '우리 반 활동' : '내가 기록한 활동'}’에서 확정해 주세요.</p>}
      {showRest && (miss.length > 0 || left > 0) && (
        <p className={styles.muted}>
          {left > 0 && `확인할 학생 ${left}명을 정해야 확정할 수 있습니다. `}
          {miss.length > 0 && `확정하려면 채울 칸: ${miss.join(', ')}. `}
          {!draft.fixedAt && '지금은 빈칸으로 두고 저장해도 됩니다.'}
        </p>
      )}
    </div>
  );
}

/** 저장한 뒤 결과 한 덩이 */
export function VolDoneBar({ r, onClose }: { r: IVolDone; onClose: () => void }): React.ReactElement {
  const sent = r.tells.filter((t) => t.state === 'sent').length;
  const self = r.tells.filter((t) => t.state === 'self').length;
  const fail = r.tells.filter((t) => t.state === 'fail');
  const said = sent + self > 0;
  const warn = fail.length > 0 || r.bad.length > 0;
  return (
    <MessageBar messageBarType={warn ? MessageBarType.warning : MessageBarType.success} isMultiline onDismiss={onClose}>
      <div>
        {r.told ? `‘${r.vol.name}’ 활동을 ${said ? '담임 선생님께 알렸습니다.' : '담임 선생님께 알리지 못했습니다.'}` : `‘${r.vol.name}’ 활동을 ${r.fixed ? '확정해 ' : ''}저장했습니다(${r.vol.students.length}명).`}
        {sent > 0 && ` 채팅을 보낸 반: ${sent}개.`}
        {self > 0 && ' 내가 담임인 반은 채팅 없이 우리 반 › 봉사활동에 나옵니다.'}
      </div>
      {fail.length > 0 && <div>알리지 못한 반: {fail.map((f) => `${clsLabel(f.cls)}(${f.why})`).join(', ')}</div>}
      {r.bad.map((b) => (
        <div key={b}>{b}</div>
      ))}
    </MessageBar>
  );
}
