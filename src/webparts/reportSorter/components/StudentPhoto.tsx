import * as React from 'react';
import styles from './ReportSorter.module.scss';
import { Graph } from '../services/graph';
import { IAppData } from '../services/config';
import { IPhotoItem, IPhotoSet, ThumbSize, loadFull, loadPhotoIndex, loadThumb, photoOf, photoSetOf, photoYearOf, showPhotoColumn } from '../services/studentPhotos';

/**
 * 학생 사진(읽기 전용). 사진이 하나도 없으면 undefined를 돌려주어 화면에 사진 칸·안내가 전혀 생기지 않게 한다.
 * 학년도 폴더 목록은 세션마다 한 번 읽는다(studentPhotos.loadPhotoIndex).
 */
export function usePhotoSet(graph: Graph | undefined, data: IAppData): IPhotoSet | undefined {
  const year = photoYearOf(data);
  const driveId = data.rosterDriveId;
  const [set, setSet] = React.useState<IPhotoSet | undefined>();
  React.useEffect(() => {
    let live = true;
    setSet(undefined);
    if (!graph || !driveId) return undefined;
    loadPhotoIndex(graph, driveId, year)
      .then((index) => {
        if (live) setSet(photoSetOf(driveId, year, index));
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [graph, driveId, year]);
  return set;
}

/** Blob → 화면용 주소(바뀌거나 사라지면 바로 돌려준다) */
function useObjectUrl(blob: Blob | undefined): string | undefined {
  const [url, setUrl] = React.useState<string | undefined>();
  React.useEffect(() => {
    if (!blob) {
      setUrl(undefined);
      return undefined;
    }
    const u = URL.createObjectURL(blob);
    setUrl(u);
    return () => URL.revokeObjectURL(u);
  }, [blob]);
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
  const [blob, setBlob] = React.useState<Blob | undefined>();
  const [open, setOpen] = React.useState(false);
  React.useEffect(() => {
    let live = true;
    setBlob(undefined);
    if (!visible) return undefined;
    loadThumb(graph, photos.driveId, item, size)
      .then((b) => {
        if (live) setBlob(b);
      })
      .catch(() => undefined);
    return () => {
      live = false;
    };
  }, [visible, graph, photos.driveId, item, size]);
  const url = useObjectUrl(blob);
  return (
    <span ref={box} style={{ display: 'inline-flex' }}>
      {url ? (
        <button ref={btn} type="button" className={`${styles.photoBtn} ${props.round ? styles.round : ''}`} onClick={() => setOpen(true)}>
          <img src={url} alt={props.name} className={props.round ? styles.personPhoto : styles.photoSmall} />
        </button>
      ) : (
        props.fallback || <span className={styles.photoSlot} />
      )}
      {open && (
        <PhotoViewer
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
  const [full, setFull] = React.useState<Blob | undefined>();
  React.useEffect(() => {
    let live = true;
    loadFull(graph, driveId, item)
      .then((b) => {
        if (live) setFull(b);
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
  const url = useObjectUrl(full || props.preview);
  return (
    <div
      className={styles.photoBack}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div className={styles.photoBox} role="dialog" aria-modal="true" aria-label={props.name}>
        {url && <img src={url} alt={props.name} className={styles.photoBig} />}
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
}
export const PhotoContext = React.createContext<IPhotoCtx | undefined>(undefined);

export function usePhotoCtx(graph: Graph | undefined, data: IAppData): IPhotoCtx | undefined {
  const set = usePhotoSet(graph, data);
  return React.useMemo(() => (graph && set ? { graph, set } : undefined), [graph, set]);
}

/** 이 표에 사진 칸을 둘지(목록 학생 가운데 한 명이라도 사진이 있을 때만) */
export function usePhotoColumn(ids: string[]): boolean {
  const ctx = React.useContext(PhotoContext);
  return showPhotoColumn(ctx && ctx.set.index, ids);
}

/** 표의 사진 칸(사진이 없는 학생은 빈 칸, 글자 없음) */
export function PhotoCell(props: { id: string; name: string }): React.ReactElement {
  const ctx = React.useContext(PhotoContext);
  const item = ctx ? photoOf(ctx.set.index, props.id) : undefined;
  return <td className={styles.photoCell}>{ctx && item && <PhotoThumb graph={ctx.graph} photos={ctx.set} item={item} name={props.name} size="small" />}</td>;
}

/** 학생 찾기 카드의 동그라미: 사진이 있으면 사진, 없으면(또는 받기 전) children(글자 동그라미) */
export function StudentAvatar(props: { id: string; name: string; children: React.ReactElement }): React.ReactElement {
  const ctx = React.useContext(PhotoContext);
  const item = ctx ? photoOf(ctx.set.index, props.id) : undefined;
  if (!ctx || !item) return props.children;
  return <PhotoThumb graph={ctx.graph} photos={ctx.set} item={item} name={props.name} size="medium" round fallback={props.children} />;
}
