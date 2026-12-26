import * as React from 'react';
import { DefaultButton, Dropdown, MessageBar, MessageBarType, SearchBox, Spinner, SpinnerSize } from '@fluentui/react';
import styles from './ReportSorter.module.scss';
import { Graph, friendlyError } from '../services/graph';
import { IAppData } from '../services/config';
import { toStudentId } from '../services/classify';
import { audit } from '../services/audit';
import { studentNameKey } from '../services/studentName';
import { IPhotoItem, IPhotoListItem, PHOTO_FOLDER, PhotoIndex, loadPhotoItems, mapPhotos, photoFor, photoKeyOf, photoListChanged, photoYearOf, photoYearPath, rosterCheckOf } from '../services/studentPhotos';
import {
  IClassRef,
  IPhotoChoices,
  IPhotoFail,
  IPhotoPick,
  IRosterFind,
  ISkipped,
  MAKE_ROOT,
  NO_CHOICE,
  NO_ROOT,
  PhotoStudent,
  classText,
  collectPhotos,
  movePhoto,
  photoJobs,
  photoRootMissing,
  planPhotos,
  removePhoto,
  rosterFind,
  uploadPhotos
} from '../services/photoUpload';
import { ICarryFile, ICarryPair, carryState, copyPhotos, decideCarry, loadCarry, oldPhotoOf } from '../services/photoCarry';
import { filesFromDrop, filesFromInput, pathOf } from './folderPick';
import { PhotoThumb } from './StudentPhoto';
import { useConfirm } from './Confirm';
import { useLeaveGuard } from './useLeaveGuard';

const ACCEPT = 'image/jpeg,image/png,.jpg,.jpeg,.png,.bmp,.webp,.zip,application/zip';
const who = (s: PhotoStudent): string => `${toStudentId(s)} ${s.name}`;

/** 손가락으로 쓰는 기기(휴대폰·태블릿): 끌어 놓기와 폴더 고르기가 없다 */
const isTouch = (): boolean => typeof window !== 'undefined' && !!window.matchMedia && window.matchMedia('(pointer: coarse)').matches;

/** 올리기 전 사진(아직 이 컴퓨터에만 있음). 보일 때만 읽고, 사라지면 돌려준다 */
function LocalPhoto(props: { photo: IPhotoPick; label: string }): React.ReactElement {
  const { photo } = props;
  const [url, setUrl] = React.useState<string | undefined>();
  React.useEffect(() => {
    let made: string | undefined;
    let live = true;
    photo
      .data()
      .then((d) => {
        if (!live) return;
        made = URL.createObjectURL(new Blob([d]));
        setUrl(made);
      })
      .catch(() => undefined);
    return () => {
      live = false;
      if (made) URL.revokeObjectURL(made);
    };
  }, [photo]);
  return <span className={styles.phFace}>{url && <img src={url} alt={props.label} loading="lazy" />}</span>;
}

/** 학번이나 이름으로 학생 고르기 */
function StudentFind(props: { find: IRosterFind; onPick: (s: PhotoStudent) => void; label: string }): React.ReactElement {
  const [q, setQ] = React.useState('');
  const k = studentNameKey(q);
  const list = k ? props.find.all.filter((s) => toStudentId(s).indexOf(k) === 0 || studentNameKey(s.name).indexOf(k) >= 0) : [];
  return (
    <div className={styles.phFind}>
      <SearchBox placeholder="학번이나 이름으로 찾기" ariaLabel={props.label} value={q} onChange={(_, v) => setQ(v || '')} />
      {k && (
        <div className={styles.phChoices}>
          {list.slice(0, 6).map((s) => (
            <button key={toStudentId(s)} type="button" className={styles.phChoice} onClick={() => props.onPick(s)}>
              {who(s)}
            </button>
          ))}
          {!list.length && <span className={styles.muted}>찾는 학생이 없습니다</span>}
          {list.length > 6 && <span className={styles.muted}>{list.length - 6}명 더 있습니다. 더 적어 주세요</span>}
        </div>
      )}
    </div>
  );
}

function Choice(props: { on?: boolean; onClick: () => void; children: React.ReactNode }): React.ReactElement {
  return (
    <button type="button" className={`${styles.phChoice} ${props.on ? styles.volOn : ''}`} aria-pressed={!!props.on} onClick={props.onClick}>
      {props.on ? '✓ ' : ''}
      {props.children}
    </button>
  );
}

/** 끌어 놓기·고르기 */
function PhotoDrop(props: { disabled: boolean; title: string; small?: boolean; onFiles: (files: File[], failed: string[]) => void }): React.ReactElement {
  const { disabled, onFiles } = props;
  const [over, setOver] = React.useState(false);
  const file = React.useRef<HTMLInputElement>(null);
  const folder = React.useRef<HTMLInputElement>(null);
  const touch = isTouch();
  const picked = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const l = e.target.files ? filesFromInput(e.target.files) : [];
    e.target.value = '';
    if (l.length) onFiles(l, []);
  };
  return (
    <div
      className={`${styles.drop} ${styles.phDrop} ${over ? styles.active : ''}`}
      onDragOver={(e) => {
        e.preventDefault();
        e.dataTransfer.dropEffect = disabled ? 'none' : 'copy';
        if (!disabled && !over) setOver(true);
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setOver(false);
      }}
      onDrop={(e) => {
        e.preventDefault();
        setOver(false);
        if (disabled) return;
        const failed: string[] = [];
        filesFromDrop(e.dataTransfer, failed)
          .then((l) => {
            if (l.length || failed.length) onFiles(l, failed);
          })
          .catch(() => undefined);
      }}
    >
      {!props.small && <div className={styles.dropIcon}>{touch ? '📷' : '📥'}</div>}
      <b>{touch ? '학생 사진을 골라 주세요' : props.title}</b>
      <div className={styles.muted}>{touch ? '사진 여러 장이나 압축 파일(zip)' : '반별 압축 파일 여러 개도, 반 폴더가 든 폴더도 한 번에 됩니다'}</div>
      <div className={styles.phDropBtns}>
        <button type="button" className={styles.volMain} disabled={disabled} onClick={() => file.current && file.current.click()}>
          사진·압축 파일 고르기
        </button>
        {!touch && <DefaultButton text="폴더 고르기" disabled={disabled} onClick={() => folder.current && folder.current.click()} />}
      </div>
      <input ref={file} type="file" multiple accept={ACCEPT} aria-label="학생 사진·압축 파일 고르기" tabIndex={-1} style={{ display: 'none' }} onChange={picked} />
      <input
        ref={(el) => {
          (folder as React.MutableRefObject<HTMLInputElement | null>).current = el;
          if (el) el.setAttribute('webkitdirectory', '');
        }}
        type="file"
        multiple
        aria-label="학생 사진 폴더 고르기"
        tabIndex={-1}
        style={{ display: 'none' }}
        onChange={picked}
      />
    </div>
  );
}

interface IPicked {
  photos: IPhotoPick[];
  skipped: ISkipped[];
  zips: number;
}

interface IDone {
  ok: boolean;
  text: string;
  failed?: IPhotoFail[];
}

/** 관리 › 학생 사진: 여러 장·폴더·압축 파일로 올리고, 반별로 보고 고친다(관리자만) */
export function AdminPhotos(props: { graph: Graph; data: IAppData }): React.ReactElement {
  const { graph, data } = props;
  const year = React.useMemo(() => photoYearOf(data), [data.settings, data.rosterYear, data.students]);
  const driveId = data.rosterDriveId;
  const find = React.useMemo(() => rosterFind(data.students), [data.students]);
  const ok = React.useMemo(() => rosterCheckOf(data.students), [data.students]);
  const [items, setItems] = React.useState<IPhotoListItem[] | undefined>();
  const [ver, setVer] = React.useState(0);
  const [noRoot, setNoRoot] = React.useState(false);
  const [loadErr, setLoadErr] = React.useState<string | undefined>();
  const [carry, setCarry] = React.useState<{ file: ICarryFile; old: PhotoIndex } | undefined>();
  const [picked, setPicked] = React.useState<IPicked | undefined>();
  const [ch, setCh] = React.useState<IPhotoChoices>(NO_CHOICE);
  const [busy, setBusy] = React.useState<string | undefined>();
  const [done, setDone] = React.useState<IDone | undefined>();
  const [open, setOpen] = React.useState(false);
  const [missing, setMissing] = React.useState(false);
  const [ask, askEl] = useConfirm();
  const lock = React.useRef(false);
  const top = React.useRef<HTMLDivElement>(null);
  // 올리기 전에 사진의 학생을 직접 고른 것이 있으면 떠나기 전에 묻는다
  useLeaveGuard(busy ? 'busy' : !!picked && ch !== NO_CHOICE && 'dirty');

  const load = React.useCallback(async (): Promise<void> => {
    if (!driveId || year === undefined) return;
    setLoadErr(undefined);
    try {
      // 파일을 고른 뒤가 아니라 화면을 열 때 폴더가 있는지부터 본다
      setNoRoot(await photoRootMissing(graph, driveId));
      const l = await loadPhotoItems(graph, driveId, year);
      setItems(l);
      setVer((n) => n + 1);
      // 새 학년도에 옮긴 기록은 없어도 되는 것이라 못 읽어도 사진 올리기는 그대로 된다
      const f = await loadCarry(graph, driveId, year).catch(() => undefined);
      setCarry(f ? { file: f, old: mapPhotos(await loadPhotoItems(graph, driveId, f.from).catch(() => [])) } : undefined);
    } catch (e) {
      setLoadErr(friendlyError(e));
    }
  }, [graph, driveId, year]);
  React.useEffect(() => {
    load().catch(() => undefined);
  }, [load]);

  const index = React.useMemo(() => mapPhotos(items || []), [items]);
  const photoOfStudent = React.useCallback((s: PhotoStudent): IPhotoItem | undefined => photoFor(index, ok, toStudentId(s), s.name), [index, ok]);
  const plan = React.useMemo(() => (picked ? planPhotos(picked.photos, find, photoOfStudent, ch) : undefined), [picked, find, photoOfStudent, ch]);
  const have = React.useMemo(() => find.all.filter((s) => !!photoOfStudent(s)).length, [find, photoOfStudent]);
  // 사진 이름인데 지금 명단의 학생에게 보이지 않는 파일(전출생·개명·옛 학번)
  const stray = React.useMemo(() => {
    const used: { [id: string]: boolean } = {};
    find.all.forEach((s) => {
      const p = photoOfStudent(s);
      if (p) used[p.id] = true;
    });
    return (items || []).filter((x) => !x.folder && photoKeyOf(x.name) && !used[x.id]).length;
  }, [find, photoOfStudent, items]);
  const cs = React.useMemo(() => (carry ? carryState(carry.file.pairs, carry.old, index, ok) : undefined), [carry, index, ok]);

  /** 하는 동안 잠그고, 끝나면 목록을 다시 읽는다 */
  const act = async (label: string, what: () => Promise<IDone | undefined>): Promise<void> => {
    if (lock.current) return;
    lock.current = true;
    setBusy(label);
    setDone(undefined);
    try {
      setDone(await what());
    } catch (e) {
      setDone({ ok: false, text: friendlyError(e) });
    } finally {
      // eslint-disable-next-line require-atomic-updates
      lock.current = false;
      setBusy(undefined);
      await load();
      if (top.current && top.current.scrollIntoView) top.current.scrollIntoView({ block: 'start' });
    }
  };

  const checkRoot = (): Promise<void> =>
    act('폴더를 확인하는 중…', async () =>
      (await photoRootMissing(graph, driveId))
        ? { ok: false, text: '아직 폴더가 보이지 않습니다. 폴더 이름과 만든 자리를 확인해 주세요.' }
        : { ok: true, text: '폴더를 찾았습니다. 이제 사진을 올릴 수 있습니다.' }
    );

  const take = async (files: File[], failed: string[]): Promise<void> => {
    if (lock.current) return;
    setDone(undefined);
    setBusy('사진을 읽는 중…');
    try {
      const r = await collectPhotos(files.map((f) => ({ path: pathOf(f), data: () => f.arrayBuffer() })));
      r.skipped.push(...failed.map((name) => ({ name, why: '읽지 못함' })));
      if (r.photos.length) {
        setCh(NO_CHOICE);
        setPicked(r);
      } else {
        const s = r.skipped[0];
        setDone({ ok: false, text: s ? `올릴 사진이 없습니다. ${s.name}: ${s.why}` : '올릴 사진이 없습니다.' });
      }
    } catch (e) {
      setDone({ ok: false, text: friendlyError(e) });
    } finally {
      setBusy(undefined);
    }
  };

  const jobs = plan ? photoJobs(plan, ch) : [];
  const upload = (): Promise<void> =>
    act('사진을 올리는 중…', async () => {
      const r = await uploadPhotos(
        graph,
        driveId,
        year!,
        jobs.map((j) => ({ id: j.id, student: j.student, old: j.old, data: j.photo.data })),
        items || [],
        { onStep: (n) => setBusy(`사진을 올리는 중…(${n}/${jobs.length})`), why: friendlyError }
      );
      audit('admin', '학생 사진 올림', r.ok);
      setPicked(undefined);
      setOpen(true);
      return { ok: !r.failed.length, text: `사진 ${r.ok}장을 올렸습니다.`, failed: r.failed };
    });

  const swap = (s: PhotoStudent, f: File): Promise<void> =>
    act('사진을 바꾸는 중…', async () => {
      const r = await uploadPhotos(graph, driveId, year!, [{ id: toStudentId(s), student: s, old: photoOfStudent(s), data: () => f.arrayBuffer() }], items || [], { why: friendlyError });
      if (r.failed.length) return { ok: false, text: `${who(s)} 사진을 바꾸지 못했습니다. ${r.failed[0].why}` };
      audit('admin', '학생 사진 바꿈', 1);
      return { ok: true, text: `${who(s)} 사진을 올렸습니다.` };
    });

  /** 새 학년도에 옮긴 사진을 지우거나 다른 학생에게 옮길 때: '아직 옮기지 못한 사진'으로 다시 뜨지 않게 적어 둔다(짝 목록에 없는 학생이면 아무것도 안 함) */
  const noCarry = (s: PhotoStudent): Promise<unknown> => decideCarry(graph, driveId, year!, [toStudentId(s)], false, ok);

  const remove = async (s: PhotoStudent, item: IPhotoItem): Promise<void> => {
    if (!(await ask(`${who(s)} 사진을 지웁니다.\n• 지운 사진은 SharePoint 휴지통에서 되살릴 수 있습니다.`, '이 사진 지우기', { safe: true }))) return;
    await act('사진을 지우는 중…', async () => {
      await noCarry(s);
      await removePhoto(graph, driveId, item.id);
      photoListChanged(driveId, year!);
      audit('admin', '학생 사진 지움', 1);
      return { ok: true, text: `${who(s)} 사진을 지웠습니다.` };
    });
  };

  const move = async (s: PhotoStudent, item: IPhotoItem, to: PhotoStudent): Promise<void> => {
    const old = photoOfStudent(to);
    const text = `지금 ${who(s)}에게 보이는 사진을 ${who(to)} 사진으로 옮깁니다.${old ? `\n• ${who(to)}의 지금 사진은 SharePoint 휴지통으로 갑니다.` : ''}`;
    if (!(await ask(text, '옮기기'))) return;
    await act('사진을 옮기는 중…', async () => {
      await noCarry(s);
      await movePhoto(graph, driveId, item, to, old, items || []);
      photoListChanged(driveId, year!);
      audit('admin', '학생 사진 옮김', 1);
      return { ok: true, text: `${who(to)} 사진으로 옮겼습니다.` };
    });
  };

  const copyCarry = (pairs: ICarryPair[], decided?: string[]): Promise<void> =>
    act('지난 사진을 새 학번으로 옮기는 중…', async () => {
      if (decided) await decideCarry(graph, driveId, year!, decided, true, ok);
      const r = await copyPhotos(graph, driveId, year!, pairs, carry!.old, (n) => setBusy(`지난 사진을 새 학번으로 옮기는 중…(${n}/${pairs.length})`));
      audit('admin', '학생 사진 새 학번으로 옮김', r.ok);
      return r.failed ? { ok: false, text: `사진 ${r.ok}장을 옮겼습니다. ${r.failed}장은 옮기지 못했으니 다시 눌러 주세요.` } : { ok: true, text: `사진 ${r.ok}장을 새 학번으로 옮겼습니다.` };
    });
  const notSame = (p: ICarryPair): Promise<void> =>
    act('적는 중…', async () => {
      await decideCarry(graph, driveId, year!, [p.b], false, ok);
      return { ok: true, text: `${p.b} ${p.bn} 학생은 지난 사진을 옮기지 않습니다. 새 사진을 올려 주세요.` };
    });

  const head = (
    <>
      <div ref={top} className={styles.volHead}>
        <h3>🖼️ 학생 사진</h3>
      </div>
      <p className={styles.muted} style={{ marginTop: 0 }}>
        {year !== undefined ? `${year}학년도 · ` : ''}관리자만 올리고 고칠 수 있습니다. 올린 사진은 학생 찾기, 수업 명단, 우리 반에서 보입니다.
      </p>
    </>
  );
  if (!driveId || year === undefined)
    return (
      <div>
        {head}
        <MessageBar messageBarType={MessageBarType.warning} isMultiline>
          학생 명단이 몇 학년도 것인지 확실하지 않아 사진을 올릴 수 없습니다. 다른 학년도 학번에 사진이 붙지 않게 막은 것입니다. 관리 › 새 학년도·학생 자료에서 학생 명단을 확인해 주세요.
        </MessageBar>
      </div>
    );
  return (
    <div>
      {head}
      {askEl}
      {loadErr && (
        <MessageBar messageBarType={MessageBarType.error} isMultiline actions={<DefaultButton text="다시 읽기" onClick={() => load().catch(() => undefined)} />} styles={{ root: { marginBottom: 8 } }}>
          올라간 사진을 읽지 못했습니다. {loadErr}
        </MessageBar>
      )}
      {noRoot && (
        <MessageBar
          messageBarType={MessageBarType.severeWarning}
          isMultiline
          role="alert"
          actions={<DefaultButton text="다시 확인" disabled={!!busy} onClick={() => checkRoot().catch(() => undefined)} />}
          styles={{ root: { marginBottom: 8 } }}
        >
          <b>사진을 넣을 &lsquo;{PHOTO_FOLDER}&rsquo; 폴더가 없어 아직 올릴 수 없습니다.</b>
          <div>{MAKE_ROOT} 만든 뒤 &lsquo;다시 확인&rsquo;을 눌러 주세요.</div>
        </MessageBar>
      )}
      {done && !(noRoot && done.text.indexOf(NO_ROOT) >= 0) && (
        <MessageBar messageBarType={done.ok ? MessageBarType.success : MessageBarType.warning} isMultiline role={done.ok ? 'status' : 'alert'} onDismiss={() => setDone(undefined)} styles={{ root: { marginBottom: 8 } }}>
          <b>{done.text}</b>
          {!!done.failed && done.failed.length > 0 && (
            <div>
              올리지 못한 사진 {done.failed.length}장:
              <ul className={styles.plainList}>
                {done.failed.slice(0, 20).map((f, i) => (
                  <li key={i}>
                    {f.id} {f.name}: {f.why}
                  </li>
                ))}
              </ul>
              {done.failed.length > 20 && `${done.failed.length - 20}장 더 있습니다.`}
            </div>
          )}
        </MessageBar>
      )}
      {busy && <Spinner size={SpinnerSize.small} label={busy} labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}
      {!items && !loadErr && !busy && <Spinner size={SpinnerSize.small} label="올라간 사진을 읽는 중…" labelPosition="right" styles={{ root: { justifyContent: 'flex-start', margin: '8px 0' } }} />}

      {picked && plan && items && (
        <CheckView
          picked={picked}
          plan={plan}
          ch={ch}
          setCh={setCh}
          find={find}
          thumb={(s, item) => <PhotoThumb key={item.id} graph={graph} photos={{ driveId, year, index, ver }} item={item} name={s.name} size="medium" fallback={<span className={styles.phFace} />} />}
          count={jobs.length}
          busy={!!busy || noRoot}
          onUpload={() => upload().catch(() => undefined)}
          onReset={() => setPicked(undefined)}
        />
      )}

      {!picked && items && (
        <>
          {cs && (cs.done > 0 || cs.todo.length > 0 || cs.ask.length > 0) && carry && (
            <CarryView
              file={carry.file}
              state={cs}
              rest={find.all.length - have - cs.ask.length - cs.todo.length}
              have={have}
              busy={!!busy}
              thumb={(p) => {
                const item = oldPhotoOf(carry.old)(p);
                return item && <PhotoThumb key={item.id} graph={graph} photos={{ driveId, year: carry.file.from, index: carry.old, ver }} item={item} name={p.an} size="medium" fallback={<span className={styles.phFace} />} />;
              }}
              onSame={(l) => copyCarry(l, l.map((p) => p.b)).catch(() => undefined)}
              onNot={(p) => notSame(p).catch(() => undefined)}
              onGo={() => copyCarry(cs.todo).catch(() => undefined)}
            />
          )}
          <div className={styles.section}>
            <PhotoDrop
              disabled={!!busy || noRoot}
              small={!!cs}
              title={cs ? '신입생·전입생 사진을 여기로 끌어 놓으세요' : '사진, 폴더, 압축 파일(zip)을 여기로 끌어 놓으세요'}
              onFiles={(l, f) => take(l, f).catch(() => undefined)}
            />
            <div className={styles.phHints}>
              <div>
                <b>리로스쿨·나이스 사진 이름 그대로</b>
                &lsquo;한여름(5).jpg&rsquo;이나 &lsquo;05한여름.jpg&rsquo;처럼 이름과 번호가 있으면 됩니다. &lsquo;10405_한여름.jpg&rsquo;처럼 학번이 있어도 됩니다.
              </div>
              <div>
                <b>반은 압축 파일·폴더 이름으로</b>
                104.zip이나 &lsquo;1학년 4반&rsquo; 폴더면 1학년 4반으로 알아봅니다. 모르면 한 번만 여쭙니다.
              </div>
              <div>
                <b>알집 파일(alz, egg)이라면</b>이 형식은 앱에서 열 수 없습니다. 압축을 풀어 폴더째 놓거나, 알집에서 zip으로 다시 압축해 주세요.
              </div>
            </div>
          </div>
          <div className={styles.section}>
            <div className={styles.phRow}>
              <b>올라간 사진</b>
              <span className={styles.muted}>
                학생 {find.all.length}명 가운데 {have}명
              </span>
              <span className={styles.phGap} />
              {have < find.all.length && (
                <DefaultButton
                  text={`사진 없는 학생 ${find.all.length - have}명`}
                  onClick={() => {
                    setMissing(true);
                    setOpen(true);
                  }}
                />
              )}
              <DefaultButton
                text={open && !missing ? '닫기' : '반별로 보고 고치기'}
                onClick={() => {
                  setOpen(missing || !open);
                  setMissing(false);
                }}
              />
            </div>
            {open && (
              <Browse
                key={missing ? 'missing' : 'class'}
                missing={missing}
                find={find}
                photoOf={photoOfStudent}
                busy={!!busy || noRoot}
                thumb={(s, item) => <PhotoThumb key={item.id} graph={graph} photos={{ driveId, year, index, ver }} item={item} name={s.name} size="medium" fallback={<span className={styles.phFace} />} />}
                onSwap={(s, f) => swap(s, f).catch(() => undefined)}
                onRemove={(s, i) => remove(s, i).catch(() => undefined)}
                onMove={(s, i, to) => move(s, i, to).catch(() => undefined)}
              />
            )}
            {stray > 0 && (
              <p className={styles.muted} style={{ marginBottom: 0 }}>
                지금 학생 명단과 맞지 않아 보이지 않는 사진 파일이 {stray}개 있습니다(전출생, 이름이 바뀐 학생 등). SharePoint의 &lsquo;{photoYearPath(year)}&rsquo; 폴더에서 확인해 지워 주세요.
              </p>
            )}
          </div>
        </>
      )}
    </div>
  );
}

/** 올리기 전 확인 */
function CheckView(props: {
  picked: IPicked;
  plan: ReturnType<typeof planPhotos>;
  ch: IPhotoChoices;
  setCh: React.Dispatch<React.SetStateAction<IPhotoChoices>>;
  find: IRosterFind;
  thumb: (s: PhotoStudent, item: IPhotoItem) => React.ReactNode;
  count: number;
  busy: boolean;
  onUpload: () => void;
  onReset: () => void;
}): React.ReactElement {
  const { picked, plan, ch, setCh, find, busy } = props;
  const [showAdd, setShowAdd] = React.useState(false);
  const [moreOld, setMoreOld] = React.useState(false);
  const asks = plan.classAsk.length + plan.pick.length + plan.dup.length + (plan.idOnly.length ? 1 : 0);
  const total = picked.photos.length + picked.skipped.length;
  const pickClass = (group: string, c: IClassRef): void => setCh((x) => ({ ...x, cls: { ...x.cls, [group]: c } }));
  const pickStudent = (key: string, id: string | undefined): void =>
    setCh((x) => {
      const student = { ...x.student };
      if (id) student[key] = id;
      else delete student[key];
      return { ...x, student };
    });
  const keepAll = (on: boolean): void => setCh((x) => ({ ...x, keep: on ? plan.replace.reduce((m: { [id: string]: boolean }, r) => ({ ...m, [r.id]: true }), {}) : {} }));
  const where = (p: IPhotoPick): string => (p.group ? `${p.group.split('/').slice(-1)[0]} › ` : '');
  const olds = moreOld ? plan.replace : plan.replace.slice(0, 20);
  return (
    <div>
      <div className={styles.volHead}>
        <h3>올리기 전 확인</h3>
        <span className={styles.muted}>
          {picked.zips ? `압축 파일 ${picked.zips}개 · ` : ''}파일 {total}개를 읽었습니다
        </span>
        <span className={styles.phGap} />
        <DefaultButton text="처음부터 다시" disabled={busy} onClick={props.onReset} />
      </div>
      <div className={styles.volStats}>
        <div>
          <b>{plan.add.length}장</b>새로 올릴 사진
        </div>
        <div>
          <b>{plan.replace.length}명</b>이미 사진이 있는 학생
        </div>
        <div className={asks ? styles.volWarnBox : undefined}>
          <b>{asks}건</b>골라 주셔야 할 것
        </div>
        <div>
          <b>{picked.skipped.length}개</b>올리지 않고 뺀 파일
        </div>
      </div>

      {asks > 0 && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            골라 주셔야 할 것 <span className={styles.muted}>고르지 않은 사진은 올리지 않습니다</span>
          </div>
          {plan.classAsk.map((g) => (
            <div key={`g${g.group}`} className={styles.phItem}>
              <span className={`${styles.phFace} ${styles.phIcon}`} aria-hidden="true">
                🗂️
              </span>
              <div className={styles.phItemMain}>
                <b>
                  {g.group ? g.group.split('/').slice(-1)[0] : '낱장 사진'} · 사진 {g.photos.length}장
                </b>
                <div className={styles.muted}>어느 반인지 알 수 없습니다. 반을 한 번만 고르면 번호와 이름으로 맞춥니다</div>
              </div>
              <div className={styles.phChoices}>
                {g.guess && <Choice onClick={() => pickClass(g.group, g.guess!)}>{classText(g.guess)} 같아요</Choice>}
                <Dropdown
                  placeholder="반 고르기"
                  ariaLabel={`${g.group || '낱장 사진'} 반 고르기`}
                  options={find.classes.map((c) => ({ key: `${c.grade}-${c.cls}`, text: classText(c), data: c }))}
                  onChange={(_, o) => o && pickClass(g.group, o.data as IClassRef)}
                  styles={{ root: { minWidth: 150 } }}
                />
              </div>
            </div>
          ))}
          {plan.idOnly.length > 0 && (
            <div className={styles.phItem}>
              <LocalPhoto photo={plan.idOnly[0]} label="" />
              <div className={styles.phItemMain}>
                <b>이름 없이 학번만 있는 사진 {plan.idOnly.length}장</b>
                <div className={styles.muted}>이번 학년도 학번이 맞는지 확인해 주세요. 지난 학년도 학번이면 다른 학생에게 붙습니다</div>
              </div>
              <div className={styles.phChoices}>
                <Choice onClick={() => setCh((x) => ({ ...x, idOnly: true }))}>이번 학년도 학번이 맞아요</Choice>
              </div>
            </div>
          )}
          {plan.pick.map((r) => (
            <div key={`p${r.photo.key}`} className={styles.phItem}>
              <LocalPhoto photo={r.photo} label={r.photo.name} />
              <div className={styles.phItemMain}>
                <b>
                  {where(r.photo)}
                  {r.photo.name}
                </b>
                <div className={styles.muted}>{r.why}</div>
              </div>
              <div className={styles.phChoices}>
                {r.candidates.map((s) => {
                  const id = toStudentId(s);
                  return (
                    <Choice key={id} on={r.chosen === id} onClick={() => pickStudent(r.photo.key, r.chosen === id ? undefined : id)}>
                      {who(s)}
                    </Choice>
                  );
                })}
                {!r.candidates.length &&
                  (r.chosen ? (
                    <Choice on onClick={() => pickStudent(r.photo.key, undefined)}>
                      {find.byId(r.chosen) ? who(find.byId(r.chosen)!) : r.chosen}
                    </Choice>
                  ) : (
                    <StudentFind find={find} label={`${r.photo.name} 학생 찾기`} onPick={(s) => pickStudent(r.photo.key, toStudentId(s))} />
                  ))}
              </div>
            </div>
          ))}
          {plan.dup.map((d) => (
            <div key={`d${d.id}`} className={styles.phItem}>
              <div className={styles.phItemMain}>
                <b>{who(d.student)}</b>
                <div className={styles.muted}>사진이 {d.photos.length}장입니다. 한 장을 눌러 골라 주세요</div>
              </div>
              <div className={styles.phChoices}>
                {d.photos.map((p, i) => (
                  <button
                    key={p.key}
                    type="button"
                    className={`${styles.phCell} ${d.chosen === p.key ? styles.phOn : ''}`}
                    aria-pressed={d.chosen === p.key}
                    aria-label={`${who(d.student)} ${i + 1}번째 사진 고르기`}
                    onClick={() => setCh((x) => ({ ...x, one: { ...x.one, [d.id]: p.key } }))}
                  >
                    <LocalPhoto photo={p} label="" />
                    <span className={styles.muted}>{d.chosen === p.key ? '✓ 고름' : `${i + 1}번째`}</span>
                  </button>
                ))}
              </div>
            </div>
          ))}
        </div>
      )}

      {plan.replace.length > 0 && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            이미 사진이 있는 학생
            <span className={styles.phGap} />
            <button type="button" className={styles.linkBtn} onClick={() => keepAll(false)}>
              모두 바꾸기
            </button>
            <button type="button" className={styles.linkBtn} onClick={() => keepAll(true)}>
              모두 그대로 두기
            </button>
          </div>
          {olds.map((r) => (
            <div key={r.id} className={styles.phItem}>
              {props.thumb(r.student, r.old!)}
              <span aria-hidden="true">→</span>
              <LocalPhoto photo={r.photo} label={`${who(r.student)} 새 사진`} />
              <div className={styles.phItemMain}>
                <b>{who(r.student)}</b>
                <div className={styles.muted}>지금 사진 → 새 사진</div>
              </div>
              <div className={styles.phChoices}>
                <Choice on={!ch.keep[r.id]} onClick={() => setCh((x) => ({ ...x, keep: { ...x.keep, [r.id]: false } }))}>
                  새 사진으로 바꾸기
                </Choice>
                <Choice on={!!ch.keep[r.id]} onClick={() => setCh((x) => ({ ...x, keep: { ...x.keep, [r.id]: true } }))}>
                  그대로 두기
                </Choice>
              </div>
            </div>
          ))}
          {plan.replace.length > olds.length && (
            <button type="button" className={styles.linkBtn} onClick={() => setMoreOld(true)}>
              {plan.replace.length - olds.length}명 더 보기
            </button>
          )}
        </div>
      )}

      {plan.add.length > 0 && (
        <div className={styles.section}>
          <div className={styles.phRow}>
            <b>새로 올릴 사진 {plan.add.length}장</b>
            <span className={styles.phGap} />
            <button type="button" className={styles.linkBtn} aria-expanded={showAdd} onClick={() => setShowAdd(!showAdd)}>
              {showAdd ? '접기' : '누구에게 맞췄는지 보기'}
            </button>
          </div>
          {showAdd && (
            <div className={styles.phGrid}>
              {plan.add.map((r) => (
                <span key={r.id} className={styles.phCell}>
                  <LocalPhoto photo={r.photo} label="" />
                  <b>{r.student.name}</b>
                  <span className={styles.muted}>{r.id}</span>
                </span>
              ))}
            </div>
          )}
        </div>
      )}

      {picked.skipped.length > 0 && (
        <div className={styles.section}>
          <b>뺀 파일 {picked.skipped.length}개</b>{' '}
          <span className={styles.muted}>
            {picked.skipped
              .slice(0, 10)
              .map((s) => `${s.name}(${s.why})`)
              .join(' · ')}
            {picked.skipped.length > 10 && ` · ${picked.skipped.length - 10}개 더`}
          </span>
        </div>
      )}

      <div className={styles.volFoot}>
        <button type="button" className={styles.volMain} disabled={busy || !props.count} onClick={props.onUpload}>
          {props.count}장 올리기
        </button>
        <span className={styles.muted}>큰 사진은 알맞은 크기로 줄이고, 파일 이름은 &lsquo;학번_이름.jpg&rsquo;로 맞춰 올립니다.</span>
      </div>
    </div>
  );
}

/** 올라간 사진 보고 고치기 */
function Browse(props: {
  missing: boolean;
  find: IRosterFind;
  photoOf: (s: PhotoStudent) => IPhotoItem | undefined;
  busy: boolean;
  thumb: (s: PhotoStudent, item: IPhotoItem) => React.ReactNode;
  onSwap: (s: PhotoStudent, f: File) => void;
  onRemove: (s: PhotoStudent, item: IPhotoItem) => void;
  onMove: (s: PhotoStudent, item: IPhotoItem, to: PhotoStudent) => void;
}): React.ReactElement {
  const { find, photoOf, missing } = props;
  const [cls, setCls] = React.useState(find.classes[0] ? `${find.classes[0].grade}-${find.classes[0].cls}` : '');
  const [q, setQ] = React.useState('');
  const [sel, setSel] = React.useState<string | undefined>();
  const [moving, setMoving] = React.useState(false);
  const file = React.useRef<HTMLInputElement>(null);
  const box = React.useRef<HTMLDivElement>(null);
  // 휴대폰에서는 고치는 칸이 사진들 아래에 있으니, 이름을 누르면 그 칸이 보이게 민다
  React.useEffect(() => {
    if (sel && box.current && box.current.scrollIntoView) box.current.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
  }, [sel]);
  const k = studentNameKey(q);
  const list = find.all
    .filter((s) => (missing ? !photoOf(s) : true))
    .filter((s) => (k ? toStudentId(s).indexOf(k) === 0 || studentNameKey(s.name).indexOf(k) >= 0 : missing || `${s.grade}-${s.cls}` === cls));
  const one = sel ? find.byId(sel) : undefined;
  const item = one && photoOf(one);
  const panel = one && list.indexOf(one) >= 0 && (
    <div className={styles.phPanel} ref={box}>
      {item ? <span className={styles.phBig}>{props.thumb(one, item)}</span> : <span className={`${styles.phFace} ${styles.phNone}`}>없음</span>}
      <b>{who(one)}</b>
      <DefaultButton text={item ? '다른 사진으로 바꾸기' : '사진 올리기'} disabled={props.busy} onClick={() => file.current && file.current.click()} />
      {item && <DefaultButton text="다른 학생 사진이에요" disabled={props.busy} aria-expanded={moving} onClick={() => setMoving(!moving)} />}
      {item && moving && <StudentFind find={find} label="이 사진의 학생 찾기" onPick={(s) => s !== one && props.onMove(one, item, s)} />}
      {item && (
        <button type="button" className={`${styles.folderBtn} ${styles.dangerLink}`} disabled={props.busy} onClick={() => props.onRemove(one, item)}>
          이 사진 지우기
        </button>
      )}
      <input
        ref={file}
        type="file"
        accept="image/jpeg,image/png,.jpg,.jpeg,.png,.bmp,.webp"
        aria-label={`${who(one)} 사진 고르기`}
        tabIndex={-1}
        style={{ display: 'none' }}
        onChange={(e) => {
          const f = e.target.files && e.target.files[0];
          e.target.value = '';
          if (f) props.onSwap(one, f);
        }}
      />
    </div>
  );
  return (
    <div style={{ marginTop: 12 }}>
      <div className={styles.phRow}>
        {!missing && (
          <Dropdown
            ariaLabel="반 고르기"
            selectedKey={cls}
            options={find.classes.map((c) => ({ key: `${c.grade}-${c.cls}`, text: classText(c) }))}
            onChange={(_, o) => {
              if (o) setCls(String(o.key));
              setQ('');
              setSel(undefined);
            }}
            styles={{ root: { minWidth: 150 } }}
          />
        )}
        <SearchBox placeholder="학번이나 이름으로 찾기" ariaLabel="올라간 사진 학생 찾기" value={q} onChange={(_, v) => setQ(v || '')} styles={{ root: { minWidth: 200 } }} />
      </div>
      <div className={styles.phSplit}>
        <div className={styles.phGrid}>
          {list.slice(0, 120).map((s) => {
            const id = toStudentId(s);
            const p = photoOf(s);
            return (
              <div key={id} className={`${styles.phCell} ${sel === id ? styles.phOn : ''}`}>
                {p ? props.thumb(s, p) : <span className={`${styles.phFace} ${styles.phNone}`}>없음</span>}
                <button
                  type="button"
                  className={styles.phName}
                  aria-pressed={sel === id}
                  aria-label={`${who(s)} 고치기`}
                  onClick={() => {
                    setMoving(false);
                    setSel(sel === id ? undefined : id);
                  }}
                >
                  <b>{s.name}</b>
                  <span className={styles.muted}>{id}</span>
                </button>
              </div>
            );
          })}
          {!list.length && <p className={styles.muted}>{missing ? '사진 없는 학생이 없습니다.' : '학생이 없습니다.'}</p>}
        </div>
        {panel || <p className={`${styles.muted} ${styles.phTip}`}>이름을 누르면 사진을 바꾸거나 지울 수 있습니다. 사진을 누르면 크게 보입니다.</p>}
      </div>
      {list.length > 120 && <p className={styles.muted}>{list.length - 120}명 더 있습니다. 학번이나 이름으로 찾아 주세요.</p>}
    </div>
  );
}

/** 새 학년도에 옮긴 결과와 확인할 학생 */
function CarryView(props: {
  file: ICarryFile;
  state: ReturnType<typeof carryState>;
  have: number;
  rest: number;
  busy: boolean;
  thumb: (p: ICarryPair) => React.ReactNode;
  onSame: (l: ICarryPair[]) => void;
  onNot: (p: ICarryPair) => void;
  onGo: () => void;
}): React.ReactElement {
  const { file, state, busy } = props;
  const [all, setAll] = React.useState(false);
  const list = all ? state.ask : state.ask.slice(0, 10);
  return (
    <>
      {state.todo.length > 0 && (
        <MessageBar messageBarType={MessageBarType.warning} isMultiline styles={{ root: { marginBottom: 8 } }} actions={<DefaultButton text="이어서 옮기기" disabled={busy} onClick={props.onGo} />}>
          새 학번으로 아직 옮기지 못한 재학생 사진이 {state.todo.length}장 있습니다.
        </MessageBar>
      )}
      <div className={styles.volStats}>
        <div>
          <b>{props.have}명</b>사진이 있는 학생
        </div>
        <div className={state.ask.length ? styles.volWarnBox : undefined}>
          <b>{state.ask.length}명</b>같은 학생인지 확인할 학생
        </div>
        <div>
          <b>{Math.max(0, props.rest)}명</b>사진을 올릴 학생
        </div>
      </div>
      {state.ask.length > 0 && (
        <div className={styles.section}>
          <div className={styles.sectionTitle}>
            같은 학생인지 확인해 주세요 <span className={styles.muted}>지난 학번이 없어 이름과 학년으로만 찾았습니다. 확인하기 전에는 사진이 보이지 않습니다</span>
          </div>
          {list.map((p) => (
            <div key={p.b} className={styles.phItem}>
              {props.thumb(p)}
              <div className={styles.phItemMain}>
                <b>{p.bn}</b>
                <div className={styles.muted}>
                  지난 학번 {p.a} → 새 학번 {p.b}
                </div>
              </div>
              <div className={styles.phChoices}>
                <button type="button" className={styles.phChoice} disabled={busy} onClick={() => props.onSame([p])}>
                  같은 학생이에요
                </button>
                <button type="button" className={styles.phChoice} disabled={busy} onClick={() => props.onNot(p)}>
                  아니에요
                </button>
              </div>
            </div>
          ))}
          <div className={styles.phRow}>
            {state.ask.length > list.length && (
              <button type="button" className={styles.linkBtn} onClick={() => setAll(true)}>
                {state.ask.length - list.length}명 더 보기
              </button>
            )}
            <span className={styles.phGap} />
            <DefaultButton text={`${state.ask.length}명 모두 같은 학생이에요`} disabled={busy} onClick={() => props.onSame(state.ask)} />
          </div>
        </div>
      )}
      <p className={styles.muted}>
        지난 {file.from}학년도 사진은 그대로 있습니다. 졸업생·전출생 사진도 들어 있고 앱은 지우지 않으니, 새 사진을 확인한 뒤 SharePoint의 &lsquo;{photoYearPath(file.from)}&rsquo; 폴더를 지워 주세요.
      </p>
    </>
  );
}
