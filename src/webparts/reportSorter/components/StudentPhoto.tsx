import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { IAppData } from '../services/config';
import {
  IOwnedBlob,
  IPhotoItem,
  IPhotoSet,
  RosterCheck,
  ThumbSize,
  loadFull,
  loadPhotoIndex,
  loadThumb,
  onPhotoListStale,
  ownedBlob,
  photoColumnFor,
  photoFor,
  photoListExpired,
  photoSetOf,
  photoYearOf,
  rosterCheckOf
} from '../services/studentPhotos';

/**
 * 학생 사진(읽기 전용). 사진이 하나도 없으면 undefined를 돌려주어 화면에 사진 칸·안내가 전혀 생기지 않게 한다.
 * 학년도 폴더 목록은 기억 시간(PHOTO_LIST_TTL) 동안 한 번 읽는다(studentPhotos.loadPhotoIndex).
 * 기억 시간이 지난 뒤 창으로 돌아오거나, 미리 보기 주소가 실패하면 목록을 다시 읽는다(미리 보기 주소는 기한이 있다)
 */
export function usePhotoSet(graph: Graph | undefined, data: IAppData): IPhotoSet | undefined {
  // 학년도를 확실히 알 때만(바꾸기 기록·수강 학년도 칸·MS 계정 앞자리) 사진을 읽는다
  const year = React.useMemo(() => photoYearOf(data), [data.settings, data.rosterYear, data.students]);
  const driveId = data.rosterDriveId;
  const [set, setSet] = React.useState<IPhotoSet | undefined>();
  const [tick, setTick] = React.useState(0);
  const shownFor = React.useRef('');
  // 목록을 읽은 차례: 같은 목록(일시 오류로 앞 목록 그대로)이 와도 작은 사진이 한 번 다시 받아 보게 한다(사진 3회차 R4)
  const reads = React.useRef(0);
  React.useEffect(() => {
    if (!driveId || year === undefined) return undefined;
    const check = (): void => {
      if (typeof document !== 'undefined' && document.visibilityState === 'hidden') return;
      if (photoListExpired(driveId, year)) setTick((n) => n + 1);
    };
    const off = onPhotoListStale((d, y) => {
      if (d === driveId && y === year) setTick((n) => n + 1);
    });
    window.addEventListener('focus', check);
    document.addEventListener('visibilitychange', check);
    return () => {
      off();
      window.removeEventListener('focus', check);
      document.removeEventListener('visibilitychange', check);
    };
  }, [driveId, year]);
  React.useEffect(() => {
    let live = true;
    const key = `${driveId || ''}|${year === undefined ? '' : year}`;
    // 드라이브·학년도가 바뀌면 바로 비운다(다른 학년도 사진이 잠깐이라도 남지 않게). 같은 목록을 다시 읽을 때는 새 목록이 올 때까지 둔다
    if (shownFor.current !== key) {
      shownFor.current = key;
      setSet(undefined);
    }
    if (!graph || !driveId || year === undefined) return undefined;
    loadPhotoIndex(graph, driveId, year)
      .then((index) => {
        if (live) setSet(photoSetOf(driveId, year, index, ++reads.current));
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, driveId, year, tick]);
  return set;
}

/** Blob → 화면용 주소. 같은 그리기에서 만들고(앞 사진 주소가 한 번이라도 남지 않게), 바뀌거나 사라지면 돌려준다 */
function useObjectUrl(blob: Blob | undefined): string | undefined {
  const url = React.useMemo(() => (blob ? URL.createObjectURL(blob) : undefined), [blob]);
  React.useEffect(
    () => () => {
      if (url) URL.revokeObjectURL(url);
    },
    [url]
  );
  return url;
}

/** 화면에 보일 때만 true(IntersectionObserver가 없으면 바로 true) */
function useVisible(ref: React.RefObject<HTMLElement>): boolean {
  const [seen, setSeen] = React.useState(false);
  React.useEffect(() => {
    if (seen) return undefined;
    const el = ref.current;
    if (!el || typeof IntersectionObserver === 'undefined') {
      setSeen(true);
      return undefined;
    }
    const io = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          setSeen(true);
          io.disconnect();
        }
      },
      { rootMargin: '200px' }
    );
    io.observe(el);
    return () => io.disconnect();
  }, [seen, ref]);
  return seen;
}

/**
 * 학생 한 명의 작은 사진 단추. 누르면 가운데에 크게 보인다.
 * 받기 전·받지 못했을 때는 fallback(학생 찾기 카드의 글자 동그라미) 또는 빈 자리.
 */
export function PhotoThumb(props: {
  graph: Graph;
  photos: IPhotoSet;
  item: IPhotoItem;
  /** 학생 이름(사진 설명 글은 이름만) */
  name: string;
  size: ThumbSize;
  /** 학생 찾기 카드: 동그란 큰 사진 */
  round?: boolean;
  fallback?: React.ReactNode;
}): React.ReactElement {
  const { graph, photos, item, size } = props;
  const box = React.useRef<HTMLSpanElement>(null);
  const btn = React.useRef<HTMLButtonElement>(null);
  const visible = useVisible(box);
  // 받은 사진은 주인(학번)과 함께 둔다: 주인이 지금 학생과 다르면 그리지 않는다
  const [held, setHeld] = React.useState<IOwnedBlob | undefined>();
  const [open, setOpen] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    if (!visible) return undefined;
    const owner = item.id;
    loadThumb(graph, { driveId: photos.driveId, year: photos.year }, item, size)
      .then((b) => {
        // 미리 보기 주소가 낡아 목록을 다시 읽는 중이면 undefined: 지금 사진은 그대로 두고 새 주소로 다시 받는다
        if (live && b) setHeld({ owner, blob: b });
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
    // photos.ver: 미리 보기 주소가 낡아 다시 읽은 목록이 일시 오류로 같은 항목을 돌려줘도 한 번 다시 받는다(빈 칸으로 남지 않게)
  }, [visible, graph, photos.driveId, photos.year, photos.ver, item, size]);
  const blob = ownedBlob(held, item.id);
  const url = useObjectUrl(blob);
  return (
    <span ref={box} style={{ display: 'inline-flex' }}>
      {url ? (
        <button
          ref={btn}
          type="button"
          className={`${styles.photoBtn} ${props.round ? styles.round : ''}`}
          aria-label={`${props.name} 사진 크게 보기`}
          title="크게 보기"
          onClick={() => setOpen(true)}
        >
          <img src={url} alt="" className={props.round ? styles.personPhoto : styles.photoSmall} />
        </button>
      ) : (
        props.fallback || <span className={styles.photoSlot} />
      )}
      {open && (
        <PhotoViewer
          key={item.id}
          graph={graph}
          driveId={photos.driveId}
          item={item}
          name={props.name}
          preview={blob}
          onClose={() => {
            setOpen(false);
            // 닫으면 연 단추로 돌아간다
            setTimeout(() => btn.current && btn.current.focus(), 0);
          }}
        />
      )}
    </span>
  );
}

/** 크게 보기: 바깥 누르기·닫기 단추·Esc로 닫힌다. 원본은 이때만 받는다 */
export function PhotoViewer(props: { graph: Graph; driveId: string; item: IPhotoItem; name: string; preview?: Blob; onClose: () => void }): React.ReactElement {
  const { onClose, graph, driveId, item } = props;
  const close = React.useRef<HTMLButtonElement>(null);
  const [full, setFull] = React.useState<IOwnedBlob | undefined>();
  React.useEffect(() => {
    let live = true;
    const owner = item.id;
    loadFull(graph, driveId, item)
      .then((b) => {
        if (live) setFull({ owner, blob: b });
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, driveId, item]);
  React.useEffect(() => {
    if (close.current) close.current.focus();
    const key = (e: KeyboardEvent): void => {
      if (e.key === 'Escape') {
        e.stopPropagation();
        onClose();
      } else if (e.key === 'Tab') {
        // 창 안에는 닫기 단추 하나뿐: 초점이 밖으로 나가지 않게
        e.preventDefault();
        if (close.current) close.current.focus();
      }
    };
    document.addEventListener('keydown', key, true);
    return () => document.removeEventListener('keydown', key, true);
  }, [onClose]);
  const url = useObjectUrl(ownedBlob(full, item.id) || props.preview);
  return (
    <div
      className={styles.photoBack}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className={styles.photoBox} role="dialog" aria-modal="true" aria-label={`${props.name} 사진`}>
        {url && <img src={url} alt={`${props.name} 사진`} className={styles.photoBig} />}
        <span className={styles.photoName}>{props.name}</span>
        <button ref={close} type="button" className={styles.photoClose} aria-label="닫기" title="닫기" onClick={onClose}>
          ✕
        </button>
      </div>
    </div>
  );
}

/** 화면 하나(수업·분반 조회, 우리 반)가 함께 쓰는 사진 자료. 사진이 없으면 undefined */
export interface IPhotoCtx {
  graph: Graph;
  set: IPhotoSet;
  /** 학번·이름이 지금 학생 시트와 같은지(다를 때는 사진을 붙이지 않는다) */
  ok: RosterCheck;
}
export const PhotoContext = React.createContext<IPhotoCtx | undefined>(undefined);

export function usePhotoCtx(graph: Graph | undefined, data: IAppData): IPhotoCtx | undefined {
  const set = usePhotoSet(graph, data);
  const ok = React.useMemo(() => rosterCheckOf(data.students), [data.students]);
  return React.useMemo(() => (graph && set ? { graph, set, ok } : undefined), [graph, set, ok]);
}

/** 이 표에 사진 칸을 둘지(학번·이름이 학생 시트와 같은 학생 가운데 한 명이라도 사진이 있을 때만) */
export function usePhotoColumn(people: { id: string; name: string }[]): boolean {
  const ctx = React.useContext(PhotoContext);
  return !!ctx && photoColumnFor(ctx.set.index, ctx.ok, people);
}

/** 표의 사진 칸(사진이 없거나 학번·이름이 학생 시트와 다르거나 off이면 빈 칸, 글자 없음) */
export function PhotoCell(props: { id: string; name: string; off?: boolean }): React.ReactElement {
  const ctx = React.useContext(PhotoContext);
  const item = ctx && !props.off ? photoFor(ctx.set.index, ctx.ok, props.id, props.name) : undefined;
  return <td className={styles.photoCell}>{ctx && item && <PhotoThumb key={item.id} graph={ctx.graph} photos={ctx.set} item={item} name={props.name} size="small" />}</td>;
}

/** 학생 찾기 카드의 동그라미: 학번·이름이 학생 시트와 같고 사진이 있으면 사진, 아니면(또는 받기 전) children(글자 동그라미) */
export function StudentAvatar(props: { id: string; name: string; children: React.ReactElement }): React.ReactElement {
  const ctx = React.useContext(PhotoContext);
  const item = ctx ? photoFor(ctx.set.index, ctx.ok, props.id, props.name) : undefined;
  if (!ctx || !item) return props.children;
  return <PhotoThumb key={item.id} graph={ctx.graph} photos={ctx.set} item={item} name={props.name} size="medium" round fallback={props.children} />;
}
