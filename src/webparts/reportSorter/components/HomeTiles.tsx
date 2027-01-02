/** 처음 화면의 기능 타일(2.4.41): 맨 위 큰 칸, 묶음, 기능 찾기, 순서 바꾸기, 전체 메뉴, 더 보기 */
import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Sheet } from './Sheet';
import { tileVars } from './tint';
import { Rich } from './Guide';
import { scrollParent } from './DragSort';
import { dropIndexGrid, gridColumns, reorder } from '../services/order';
import { DEPT_GROUP, GROUP_NAME_MAX, IHomeGroup, IHomePrefs, canMove, groupTiles, soloTiles } from '../services/homeGroups';
import { TEXT_SIZES, onTextSize, readTextSize, saveTextSize } from '../services/textSize';

export interface ITile {
  key: string;
  icon: string;
  title: string;
  who: string;
  desc: string;
  color: string;
  /** paused = 점검 중 회색 타일, checking = 담당자 확인 중. 없으면 바로 열 수 있음 */
  state?: 'paused' | 'checking';
  /** 회색 타일에 보일 안내 */
  note?: string;
  /** 점검 중이어도 관리자가 열 수 있음 */
  adminOpen?: boolean;
}

/** 찾기에서 함께 걸리는 말 */
const WORDS: { [key: string]: string } = {
  chat: '카톡 메시지 투표 회람 공문 모임 부서 담임 부장 파일 일대일 1:1',
  classChange: '보강 시간표 변경 감독 시험 대강 엑셀 담임 아침',
  upload: '과제 수행평가 설문 팀즈 과제 제출 생기부 hwp 엑셀 zip 폴더 담임',
  volunteer: '나이스 확인서 관리대장 생기부 담임',
  myclass: '담임 출결 결석 조퇴 자리 배치 학생 사진 전출 세특 보고서',
  lookup: '분반 이동반 동아리 학번 계정 명단 시간표 반별 수업 복사',
  schedule: '빈 시간 공강 보강 회의 교실 강의실',
  enrollment: '전학 자퇴 휴학 전입생 인원 반 이름',
  duty: '급식 중식 정문 경건반 감독 지도',
  rooms: '과학실 컴퓨터실 예약 교실',
  training: '연수 이수증 필수 연수 제출 현황',
  m365: '비밀번호 라이선스 그룹 계정 오피스 로그인 연락처 관리자',
  ttMake: '시수 편성 새 학기 엑셀 조건',
  classAssign: '신입생 새 학년 성적 반편성 엑셀 학번',
  admin: '설정 담당자 공지 사용 기록',
  weekly: '부서 이번 주 계획표 일정'
};

const plain = (s: string): string => s.toLowerCase().replace(/[\s·.,*]/g, '');
const hit = (t: ITile, q: string): boolean => q.split(/\s+/).filter(Boolean).every((w) => plain(`${t.title} ${WORDS[t.key] || ''} ${t.desc}`).indexOf(plain(w)) >= 0);
const limited = (who: string): boolean => /관리자|담당/.test(who) && !/^모든/.test(who);

/** 타일 안의 그림과 글(관리 › 설명 고치기의 미리 보기에서도 쓴다) */
export function TileFace({ t, small, line }: { t: ITile; small?: boolean; line?: string }): React.ReactElement {
  const text = line !== undefined ? line : t.desc;
  return (
    <>
      <span className={styles.nIcon} aria-hidden="true">{t.icon}</span>
      <span className={styles.nText}>
        <b>{t.title}</b>
        {text.trim() && !small && <span><Rich text={text} /></span>}
      </span>
    </>
  );
}

/** 열 수 없는 회색 타일(점검 중, 담당자 확인 중) */
function OffTile({ t, solo, onPick }: { t: ITile; solo?: boolean; onPick: (k: string) => void }): React.ReactElement {
  const wait = t.state === 'checking';
  return (
    <div className={`${styles.nTile} ${styles.nTileOff} ${solo ? styles.nSolo : ''}`} data-tile={t.key} data-solo={solo ? '' : undefined} aria-busy={wait || undefined} title={t.note}>
      <span className={styles.nIcon} aria-hidden="true">{t.icon}</span>
      <span className={styles.nText}>
        <b>{t.title}</b>
        <span className={styles.nState}>{wait ? '⏳ 담당자 확인 중' : '🔧 점검 중'}</span>
        {t.note && <span>{t.note}</span>}
        {t.adminOpen && <button type="button" className={styles.adminOpen} onClick={() => onPick(t.key)}>🔒 관리자로 열기 →</button>}
      </span>
    </div>
  );
}

function Tiles({ tiles, small, who, onPick }: { tiles: ITile[]; small: boolean; who?: boolean; onPick: (k: string) => void }): React.ReactElement {
  return (
    <div className={`${styles.nTiles} ${small ? styles.nTilesSmall : ''}`}>
      {tiles.map((t) => t.state ? <OffTile key={t.key} t={t} onPick={onPick} /> : (
        <button key={t.key} type="button" className={styles.nTile} style={tileVars(t.color)} onClick={() => onPick(t.key)} data-tile={t.key}>
          <TileFace t={t} small={small} />
          {who && limited(t.who) && t.key !== 'admin' && <span className={styles.nWho}>담당자</span>}
        </button>
      ))}
    </div>
  );
}

/** 묶음 밖 맨 위의 큰 칸. onPick이 없으면(순서 바꾸기 중) 누를 수 없다 */
export function Solo({ tiles, onPick }: { tiles: ITile[]; onPick?: (k: string) => void }): React.ReactElement | null {
  const list = soloTiles(tiles);
  if (!list.length) return null;
  return (
    <div className={`${styles.nSolos} ${onPick ? '' : styles.nSolosFixed}`}>
      {list.map((t) => {
        if (!onPick) return <div key={t.key} className={`${styles.nTile} ${styles.nSolo}`} style={tileVars(t.color)} data-solo=""><TileFace t={t} line="묶음 밖에서 늘 맨 위" /></div>;
        if (t.state) return <OffTile key={t.key} t={t} solo onPick={onPick} />;
        return (
          <button key={t.key} type="button" className={`${styles.nTile} ${styles.nSolo}`} style={tileVars(t.color)} onClick={() => onPick(t.key)} data-tile={t.key} data-solo="">
            <TileFace t={t} />
            <span className={styles.nGo} aria-hidden="true">›</span>
          </button>
        );
      })}
    </div>
  );
}

/** 기능 찾기 + 묶음별 기능 */
export function Finder({ tiles, small, prefs, onPick, autoFocus, bar, solo }: { tiles: ITile[]; small: boolean; solo?: boolean; prefs: IHomePrefs; onPick: (k: string) => void; autoFocus?: boolean; bar?: React.ReactNode }): React.ReactElement {
  const [q, setQ] = React.useState('');
  const box = React.useRef<HTMLInputElement>(null);
  const found = q.trim() ? tiles.filter((t) => hit(t, q.trim())) : undefined;
  const first = found && found.filter((t) => !t.state)[0];
  return (
    <div className={styles.nFinder}>
      <div className={styles.nFindRow}>
        <label className={styles.nFind}>
          <svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="8.5" cy="8.5" r="5.5" /><path d="m13 13 4.5 4.5" /></svg>
          <span className={styles.srOnly}>기능 찾기</span>
          <input
            ref={box}
            type="search"
            autoFocus={autoFocus}
            value={q}
            placeholder="기능 찾기 (예: 결석, 빈 시간, 연수)"
            autoComplete="off"
            onChange={(e) => {
              const el = e.target;
              setQ(el.value);
              // 찾은 결과가 화면 아래로 숨지 않게 찾기 칸을 위로 올린다
              if (el.value.trim() && el.getBoundingClientRect().top > window.innerHeight * 0.4) window.requestAnimationFrame(() => el.scrollIntoView({ block: 'start' }));
            }}
            onKeyDown={(e) => {
              // 한글을 조합하는 중의 Enter는 글자를 마치는 것이라 열지 않는다
              if (e.key === 'Enter' && !e.nativeEvent.isComposing && first) onPick(first.key);
            }}
          />
        </label>
      </div>
      {found ? (
        <section>
          <h3 role="status">{found.length ? `찾은 기능 ${found.length}개` : `‘${q.trim()}’에 맞는 기능 없음`}</h3>
          {!found.length && (
            <div className={styles.nNone}>
              <p>‘출결’이나 ‘예약’처럼 하려는 일을 짧게 적으면 더 잘 찾습니다.</p>
              <button type="button" className={styles.nHelp} onClick={() => { setQ(''); if (box.current) box.current.focus(); }}>모든 기능 보기</button>
            </div>
          )}
          <Tiles tiles={found} small={small} who onPick={onPick} />
        </section>
      ) : (
        <>
          {solo && <Solo tiles={tiles} onPick={onPick} />}
          {groupTiles(tiles, prefs).map((g) => (
            <section key={g.id} data-home-group={g.id}>
              <h3>{g.name}</h3>
              <Tiles tiles={g.list} small={small} onPick={onPick} />
            </section>
          ))}
        </>
      )}
      {!found && bar}
    </div>
  );
}

// ---------------------------------------------------------------- 순서 바꾸기

interface IDrop {
  /** 놓일 묶음 */
  g: string;
  /** 그 묶음에서 끄는 기능을 뺀 나머지 가운데 몇 번째 앞 */
  i: number;
  /** 선을 그을 기능과 그 앞·뒤 */
  mark?: string;
  after?: boolean;
}
interface IDrag {
  key: string;
  g: string;
  i: number;
  moved: boolean;
  drop?: IDrop;
}
/** 이만큼 움직여야 끌기로 본다 */
const THRESHOLD = 6;
/** 위아래 끝에서 이만큼 안쪽이면 화면을 굴린다 */
const EDGE = 48;

/** 묶음은 위·아래 단추로, 기능은 끌거나 화살표로 옮긴다(다른 묶음으로도) */
export function ArrangeGroups({ tiles, prefs, zoom, buttons, warn, onGroups, onMove, onName, onSay }: {
  tiles: ITile[];
  prefs: IHomePrefs;
  /** 글자 크기 배수(끄는 타일이 손가락을 그대로 따라오게) */
  zoom: number;
  buttons: React.ReactNode;
  warn?: React.ReactNode;
  onGroups: (next: string[]) => void;
  /** groups = 지금 보이는 묶음, key를 to 묶음의 i번째로 */
  onMove: (groups: IHomeGroup<ITile>[], key: string, to: string, i: number) => void;
  onName: (id: string, name: string) => void;
  onSay: (t: string) => void;
}): React.ReactElement {
  const groups = groupTiles(tiles, prefs, true);
  const wrap = React.useRef<HTMLDivElement>(null);
  const [drag, setDrag] = React.useState<IDrag | undefined>();
  const live = React.useRef<IDrag | undefined>();
  const hold = React.useRef<{ el: HTMLElement; grip: HTMLElement; id: number; x: number; y: number; lx: number; ly: number; sy: number } | undefined>();
  const box = React.useRef<HTMLElement | undefined>();
  const raf = React.useRef(0);
  const ratio = React.useRef(zoom);
  ratio.current = zoom;
  const [just, setJust] = React.useState('');
  // 기능이 한 줄에 하나씩이면 옮길 자리 선을 가로로, 여럿이면 세로로 긋는다
  const [one, setOne] = React.useState(false);
  React.useLayoutEffect(() => {
    const look = (): void => {
      const el = wrap.current && wrap.current.querySelector(`.${styles.nTiles}`);
      if (el) setOne(window.getComputedStyle(el).gridTemplateColumns.trim().split(/\s+/).length < 2);
    };
    look();
    window.addEventListener('resize', look);
    return () => window.removeEventListener('resize', look);
  }, [zoom]);
  React.useEffect(() => {
    if (!just) return undefined;
    const t = window.setTimeout(() => setJust(''), 1600);
    return () => window.clearTimeout(t);
  }, [just]);

  const nameOf = (id: string): string => (groups.filter((g) => g.id === id)[0] || { name: '' }).name;
  const movable = (g: IHomeGroup<ITile>): ITile[] => (g.id === DEPT_GROUP ? [] : g.list.filter((t) => canMove(t.key)));
  const slot = (key: string): HTMLElement | null => wrap.current && wrap.current.querySelector<HTMLElement>(`[data-key="${key}"]`);
  const scrolled = (): number => (box.current ? box.current.scrollTop : window.scrollY);

  // 옮긴 뒤 누른 단추가 손가락 아래에 그대로 있게 화면을 그만큼 굴리고, 초점을 되돌린다
  const keep = React.useRef<{ find: () => HTMLElement | null; top?: number; focus: () => HTMLElement | null } | undefined>();
  React.useLayoutEffect(() => {
    const k = keep.current;
    keep.current = undefined;
    const el = k && k.find();
    if (!k || !el) return;
    const by = k.top === undefined ? 0 : el.getBoundingClientRect().top - k.top;
    const sc = scrollParent(wrap.current);
    if (sc) sc.scrollTop += by;
    else if (by) window.scrollBy(0, by);
    const f = k.focus();
    if (f) f.focus({ preventScroll: true });
  });

  /** stay: 화면을 옮긴 만큼 굴리지 않는다(끌어 놓은 자리는 손이 있던 곳) */
  const put = (key: string, to: string, i: number, focus: () => HTMLElement | null, stay?: boolean): void => {
    const t = tiles.filter((x) => x.key === key)[0];
    const from = groups.filter((g) => g.list.some((x) => x.key === key))[0];
    const el = slot(key);
    if (el) keep.current = { find: () => slot(key), top: stay ? undefined : el.getBoundingClientRect().top, focus };
    onMove(groups, key, to, i);
    setJust(key);
    const target = groups.filter((g) => g.id === to)[0];
    const n = target ? movable(target).length + (from === target ? 0 : 1) : 1;
    onSay(from && from.id !== to ? `‘${t.title}’을(를) ‘${nameOf(from.id)}’에서 ‘${nameOf(to)}’ 묶음으로 옮겼습니다. ${n}개 중 ${i + 1}번째입니다.` : `‘${t.title}’을(를) ‘${nameOf(to)}’ 묶음 ${n}개 중 ${i + 1}번째로 옮겼습니다.`);
  };

  /** 앞뒤로 by칸. 묶음 끝을 넘으면 옆 묶음으로 건너간다. 갈 곳이 없으면 undefined */
  const stepTo = (g: IHomeGroup<ITile>, i: number, by: number): { to: string; i: number; cross: boolean } | undefined => {
    const n = movable(g).length;
    if (i + by >= 0 && i + by < n) return { to: g.id, i: i + by, cross: false };
    const open = groups.filter((x) => x.id !== DEPT_GROUP);
    const next = open[open.indexOf(g) + (by < 0 ? -1 : 1)];
    if (next) return { to: next.id, i: by < 0 ? movable(next).length : 0, cross: true };
    const end = by < 0 ? 0 : n - 1;
    return end === i ? undefined : { to: g.id, i: end, cross: false };
  };

  const moveGroup = (i: number, dir: number): void => {
    const g = groups[i];
    const find = (): HTMLElement | null => wrap.current && wrap.current.querySelector<HTMLElement>(`[data-group="${g.id}"]`);
    const el = find();
    if (el)
      keep.current = {
        find,
        top: el.getBoundingClientRect().top,
        focus: () => {
          const b = find()!.querySelectorAll<HTMLButtonElement>('[data-group-move]');
          const same = b[dir < 0 ? 0 : 1];
          return same.disabled ? b[dir < 0 ? 1 : 0] : same;
        }
      };
    onGroups(reorder(groups.map((x) => x.id), i, i + dir));
    setJust(g.id);
    onSay(`‘${g.name}’ 묶음을 ${groups.length}개 중 ${i + dir + 1}번째로 옮겼습니다.`);
  };

  // ---------- 끌기 ----------
  const set = (d: IDrag | undefined): void => {
    live.current = d;
    setDrag(d);
  };
  const follow = (): void => {
    const h = hold.current;
    if (h && live.current && live.current.moved) h.el.style.transform = `translate(${(h.lx - h.x) / ratio.current}px, ${(h.ly - h.y + scrolled() - h.sy) / ratio.current}px) rotate(-1.2deg)`;
  };
  const release = (): void => {
    const h = hold.current;
    hold.current = undefined;
    if (raf.current) window.cancelAnimationFrame(raf.current);
    raf.current = 0;
    if (h) {
      h.el.style.transform = '';
      try {
        if (h.grip.hasPointerCapture(h.id)) h.grip.releasePointerCapture(h.id);
      } catch {
        /* 이미 놓음 */
      }
    }
    if (live.current) set(undefined);
  };
  /** 손가락 자리에서 놓일 곳. 묶음 밖 멀리면 undefined(놓으면 그대로 둠) */
  const dropAt = (d: IDrag, x: number, y: number): IDrop | undefined => {
    let best: { g: IHomeGroup<ITile>; far: number } | undefined;
    groups.forEach((g) => {
      const el = g.id !== DEPT_GROUP && wrap.current && wrap.current.querySelector(`[data-group="${g.id}"]`);
      if (!el) return;
      const r = el.getBoundingClientRect();
      if (x < r.left - 60 || x > r.right + 60) return;
      const far = Math.max(r.top - y, y - r.bottom, 0);
      if (!best || far < best.far) best = { g, far };
    });
    if (!best || best.far > 60) return undefined;
    const g = best.g;
    const all = movable(g);
    const rest = all.filter((t) => t.key !== d.key);
    if (!rest.length) return { g: g.id, i: 0 };
    const rects = all.map((t) => { const e = slot(t.key); return e ? e.getBoundingClientRect() : undefined; });
    const near = Math.min(dropIndexGrid(rects, x, y, 0), all.length - 1);
    const r = rects[near];
    // 같은 묶음에서는 올라간 기능의 자리를 차지하고, 다른 묶음에서는 그 기능의 앞 절반·뒤 절반으로 가른다
    if (g.id === d.g) return near === d.i ? { g: g.id, i: d.i } : { g: g.id, i: near, mark: all[near].key, after: near > d.i };
    const after = !!r && (one ? y > r.top + r.height / 2 : y > r.bottom || (y >= r.top && x > r.left + r.width / 2));
    return { g: g.id, i: near + (after ? 1 : 0), mark: all[near].key, after };
  };
  const loop = (): void => {
    raf.current = 0;
    const d = live.current;
    const h = hold.current;
    if (!d || !h || !d.moved || !wrap.current) return;
    const bar = wrap.current.querySelector('[data-arrange-bar]');
    const edge = box.current ? box.current.getBoundingClientRect() : undefined;
    const top = Math.max(edge ? edge.top : 0, bar ? bar.getBoundingClientRect().bottom : 0);
    const bottom = Math.min(window.innerHeight, edge ? edge.bottom : window.innerHeight);
    const all = wrap.current.getBoundingClientRect();
    let by = h.ly < top + EDGE ? -Math.ceil((top + EDGE - h.ly) / 4) : h.ly > bottom - EDGE ? Math.ceil((h.ly - bottom + EDGE) / 4) : 0;
    // 첫 묶음과 마지막 묶음이 다 보이면 더 굴리지 않는다
    if ((by < 0 && all.top > 20) || (by > 0 && all.bottom < bottom - 20)) by = 0;
    if (by) {
      if (box.current) box.current.scrollTop += Math.max(-24, Math.min(24, by));
      else window.scrollBy(0, Math.max(-24, Math.min(24, by)));
      set({ ...d, drop: dropAt(d, h.lx, h.ly) });
      follow();
      raf.current = window.requestAnimationFrame(loop);
    }
  };
  React.useEffect(() => {
    const onScroll = (): void => follow();
    // 끄는 중 Esc = 끌기만 그만두기(순서 바꾸기까지 끝나지 않게 먼저 잡는다)
    const esc = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape' || !live.current) return;
      e.stopPropagation();
      e.preventDefault();
      release();
    };
    window.addEventListener('scroll', onScroll, { passive: true, capture: true });
    window.addEventListener('keydown', esc, true);
    return () => {
      window.removeEventListener('scroll', onScroll, true);
      window.removeEventListener('keydown', esc, true);
      if (raf.current) window.cancelAnimationFrame(raf.current);
    };
  }, []);

  const drop = drag && drag.moved ? drag.drop : undefined;
  const dragged = drag && drag.moved ? tiles.filter((t) => t.key === drag.key)[0] : undefined;
  const stay = !!drag && !!drop && drop.g === drag.g && drop.i === drag.i;
  const grip = (g: IHomeGroup<ITile>, t: ITile, i: number, n: number): React.ReactElement => (
    <span
      role="button"
      tabIndex={0}
      className={`${styles.dragHandle} ${styles.tileGrip}`}
      data-grip={t.key}
      title="끌어서 옮기기"
      aria-label={`${t.title}, ‘${g.name}’ 묶음 ${n}개 중 ${i + 1}번째. 끌거나 화살표 키로 옮기기`}
      aria-keyshortcuts="ArrowLeft ArrowRight ArrowUp ArrowDown"
      onPointerDown={(e) => {
        if (e.button !== 0 || !e.isPrimary) return;
        const el = e.currentTarget.closest<HTMLElement>('[data-card]');
        if (!el) return;
        e.preventDefault();
        release();
        // 고치던 묶음 이름의 한글 조합을 먼저 마친다
        const act = document.activeElement as HTMLElement | null;
        if (act && act !== e.currentTarget && typeof act.blur === 'function') act.blur();
        e.currentTarget.focus({ preventScroll: true });
        try {
          e.currentTarget.setPointerCapture(e.pointerId);
        } catch {
          /* 무시 */
        }
        box.current = scrollParent(wrap.current);
        hold.current = { el, grip: e.currentTarget, id: e.pointerId, x: e.clientX, y: e.clientY, lx: e.clientX, ly: e.clientY, sy: scrolled() };
        set({ key: t.key, g: g.id, i, moved: false });
      }}
      onPointerMove={(e) => {
        const d = live.current;
        const h = hold.current;
        if (!d || !h || e.pointerId !== h.id) return;
        h.lx = e.clientX;
        h.ly = e.clientY;
        if (!d.moved && Math.abs(h.lx - h.x) < THRESHOLD && Math.abs(h.ly - h.y) < THRESHOLD) return;
        set({ ...d, moved: true, drop: dropAt(d, h.lx, h.ly) });
        follow();
        if (!raf.current) raf.current = window.requestAnimationFrame(loop);
      }}
      onPointerUp={(e) => {
        const d = live.current;
        const h = hold.current;
        if (!d || !h || e.pointerId !== h.id) return;
        const out = e.clientY < 0 || e.clientY > window.innerHeight || e.clientX < 0 || e.clientX > window.innerWidth;
        const to = d.moved && !out ? dropAt(d, e.clientX, e.clientY) : undefined;
        release();
        if (to && !(to.g === d.g && to.i === d.i)) {
          put(d.key, to.g, to.i, () => wrap.current && wrap.current.querySelector<HTMLElement>(`[data-grip="${d.key}"]`), true);
        }
      }}
      onPointerCancel={release}
      onLostPointerCapture={release}
      onKeyDown={(e) => {
        const way = ['ArrowLeft', 'ArrowUp', 'ArrowRight', 'ArrowDown'].indexOf(e.key);
        if (way < 0 || e.altKey || e.ctrlKey || e.metaKey) return;
        e.preventDefault();
        const row = way % 2 ? gridColumns(movable(g).map((x) => { const el = slot(x.key); return el ? el.getBoundingClientRect() : undefined; })) : 1;
        const s = stepTo(g, i, way < 2 ? -row : row);
        if (s) put(t.key, s.to, s.i, () => wrap.current && wrap.current.querySelector<HTMLElement>(`[data-grip="${t.key}"]`));
      }}
    >
      <span className={styles.tileGripMark} aria-hidden="true">⠿</span>
    </span>
  );
  const steps = (g: IHomeGroup<ITile>, t: ITile, i: number): React.ReactElement => (
    <span className={styles.nStep}>
      {[-1, 1].map((d) => {
        const s = stepTo(g, i, d);
        const at = (way: number): HTMLButtonElement | null => wrap.current && wrap.current.querySelector<HTMLButtonElement>(`[data-step="${t.key}:${way}"]`);
        return (
          <button
            key={d}
            type="button"
            data-step={`${t.key}:${d}`}
            disabled={!s}
            aria-label={s && s.cross ? `${t.title}, ‘${nameOf(s.to)}’ 묶음으로 옮기기` : `${t.title} ${d < 0 ? '앞으로' : '뒤로'}`}
            title={s && s.cross ? `‘${nameOf(s.to)}’ 묶음으로` : undefined}
            onClick={() => s && put(t.key, s.to, s.i, () => { const b = at(d); return b && b.disabled ? at(-d) : b; })}
          >
            {one ? (d < 0 ? '▲' : '▼') : s && s.cross ? (d < 0 ? '▲ 위 묶음' : '▼ 아래 묶음') : d < 0 ? '◀ 앞으로' : '뒤로 ▶'}
          </button>
        );
      })}
    </span>
  );

  return (
    <div ref={wrap} className={styles.nArrange} data-one={one ? '' : undefined} data-dragging={dragged ? '' : undefined}>
      <div className={styles.arrangeBar} data-arrange-bar="">
        <span>
          {dragged ? (
            drop && !stay ? <><b>{dragged.title}</b> → <b>{nameOf(drop.g)}</b> {drop.i + 1}번째</> : <><b>{dragged.title}</b>: 여기서 놓으면 그대로 둡니다</>
          ) : (
            <><b>기능은 끌거나 화살표로</b> 옮깁니다. 묶음 끝에서 더 가면 <b>다른 묶음으로</b> 넘어갑니다.</>
          )}
          {warn}
        </span>
        <span className={styles.arrangeBtns}>{buttons}</span>
      </div>
      {groups.map((g, gi) => {
        const can = movable(g);
        const fixed = g.list.filter((t) => can.indexOf(t) < 0);
        const into = !!drop && drop.g === g.id && !stay;
        return (
          <section key={g.id} className={`${styles.nGroup} ${into ? styles.nGroupOn : ''} ${just === g.id ? styles.nGroupJust : ''}`} aria-label={`${g.name} 묶음`} data-group={g.id}>
            <div className={styles.nGroupHead}>
              <GroupName g={g} onName={onName} />
              <span>
                <button type="button" data-group-move="up" disabled={gi === 0} onClick={() => moveGroup(gi, -1)} aria-label={`${g.name} 묶음을 위로`}>▲ 묶음 위로</button>
                <button type="button" data-group-move="down" disabled={gi === groups.length - 1} onClick={() => moveGroup(gi, 1)} aria-label={`${g.name} 묶음을 아래로`}>▼ 아래로</button>
              </span>
            </div>
            {!can.length && g.id !== DEPT_GROUP && (
              <p className={`${styles.nEmpty} ${into ? styles.nEmptyOn : ''}`}>{into ? '여기에 놓기' : '빈 묶음입니다. 기능을 여기로 끌어 놓으세요. 비워 두면 처음 화면에는 보이지 않습니다.'}</p>
            )}
            <div className={styles.nTiles}>
              {can.map((t, i) => {
                const from = !!dragged && dragged.key === t.key;
                const mark = into && drop && drop.mark === t.key ? (drop.after ? styles.dropAfter : styles.dropBefore) : '';
                return (
                  <div key={t.key} className={`${styles.nSlot} ${from ? styles.dragFrom : ''} ${mark} ${just === t.key ? styles.nSlotJust : ''}`} data-key={t.key}>
                    <div className={styles.nTile} style={tileVars(t.color)} data-card="">
                      <TileFace t={t} line="" />
                      {steps(g, t, i)}
                      {grip(g, t, i, can.length)}
                    </div>
                    {from && <span className={styles.nHere} aria-hidden="true">{stay || !drop ? '원래 자리' : ''}</span>}
                  </div>
                );
              })}
              {fixed.map((t) => (
                <div key={t.key} className={`${styles.nSlot} ${styles.nSlotFixed}`}>
                  <div className={styles.nTile} style={tileVars(t.color)}><TileFace t={t} line={t.key === 'admin' ? '이 묶음에서 늘 맨 끝' : undefined} /></div>
                </div>
              ))}
            </div>
          </section>
        );
      })}
    </div>
  );
}

/** 묶음 이름 칸: 적는 대로 저장하고, 비우면 원래 이름으로 돌아간다 */
function GroupName({ g, onName }: { g: IHomeGroup<ITile>; onName: (id: string, name: string) => void }): React.ReactElement {
  const [text, setText] = React.useState(g.name);
  const typing = React.useRef(false);
  // '학교 기본 순서로'나 취소로 이름이 바뀌면 칸도 따라간다
  React.useEffect(() => {
    if (!typing.current) setText(g.name);
  }, [g.name]);
  return (
    <label className={styles.nGroupName}>
      <span className={styles.srOnly}>묶음 이름(비우면 {g.base})</span>
      <input
        value={text}
        placeholder={g.base}
        maxLength={GROUP_NAME_MAX}
        autoComplete="off"
        data-group-name={g.id}
        onFocus={() => { typing.current = true; }}
        onChange={(e) => {
          setText(e.target.value);
          onName(g.id, e.target.value);
        }}
        onBlur={() => {
          typing.current = false;
          setText(text.replace(/\s+/g, ' ').trim() || g.base);
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter' && !e.nativeEvent.isComposing) e.currentTarget.blur();
        }}
      />
      <span aria-hidden="true">✏️</span>
    </label>
  );
}

// ---------------------------------------------------------------- 맨 위 줄

/** 어디서나 여는 전체 메뉴 */
export function AllMenu({ tiles, prefs, onPick }: { tiles: ITile[]; prefs: IHomePrefs; onPick: (k: string) => void }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  return (
    <>
      <button type="button" className={styles.navBtn} aria-haspopup="dialog" onClick={() => setOpen(true)}>
        ☰ <span className={styles.nLong}>전체 </span>메뉴
      </button>
      {open && (
        <Sheet title="전체 메뉴" onClose={() => setOpen(false)} width={860}>
          <Finder solo tiles={tiles} small={false} prefs={prefs} autoFocus={window.innerWidth > 900} onPick={(k) => { setOpen(false); onPick(k); }} />
        </Sheet>
      )}
    </>
  );
}

/** 지금 글자 크기(내 설정을 다시 읽거나 더 보기에서 고르면 바뀐다) */
export function useTextSize(phone: boolean): number {
  const [, tick] = React.useState(0);
  React.useEffect(() => onTextSize(() => tick((n) => n + 1)), []);
  return readTextSize(phone);
}

/** 덜 쓰는 단추를 모은 더 보기 */
export function MoreMenu({ phone, children }: { phone: boolean; children: React.ReactNode }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const size = useTextSize(phone);
  const box = React.useRef<HTMLDivElement>(null);
  const btn = React.useRef<HTMLButtonElement>(null);
  React.useEffect(() => {
    if (!open) return undefined;
    const out = (e: MouseEvent): void => { if (box.current && !box.current.contains(e.target as Node)) setOpen(false); };
    const key = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape') return;
      e.stopPropagation();
      setOpen(false);
      if (btn.current) btn.current.focus();
    };
    document.addEventListener('mousedown', out);
    document.addEventListener('keydown', key, true);
    return () => { document.removeEventListener('mousedown', out); document.removeEventListener('keydown', key, true); };
  }, [open]);
  return (
    <div className={styles.nMoreBox} ref={box}>
      <button ref={btn} type="button" className={styles.navBtn} aria-label="더 보기" aria-expanded={open} onClick={() => setOpen(!open)}>
        ⋯ <span className={styles.nLong}>더 보기</span>
      </button>
      {/* 닫아도 그대로 둔다: 오류·개선 요청을 적던 창이 메뉴와 함께 사라지지 않게 */}
      <div className={`${styles.nMore} ${open ? '' : styles.nMoreClosed}`} onClick={(e) => { const el = e.target as HTMLElement; if (el.closest('a, button') && !el.closest('[data-keep]')) setOpen(false); }}>
        {children}
        <div data-keep="" className={styles.nSize} role="group" aria-label="글자 크기">
          <span>글자 크기</span>
          <span className={styles.segment}>
            {TEXT_SIZES.map(([t, v]) => (
              <button key={t} type="button" className={size === v ? styles.segOn : ''} aria-pressed={size === v} onClick={() => saveTextSize(phone, v)}>{t}</button>
            ))}
          </span>
        </div>
      </div>
    </div>
  );
}
