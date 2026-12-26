/**
 * 새 학년도에 재학생 사진 옮기기.
 *
 * 새 학년도 바꾸기로 학생 명단이 바뀌면 학번이 모두 달라진다. 같은 학생을 센스쿨 계정과 같은 규칙(newYear.pairStudents:
 * 지난 학번·지난 계정·MS 계정 → 이름과 지난 학년)으로 찾아, 지난 학년도 폴더의 사진을 새 학년도 폴더에 '새학번_이름.jpg'로 복사한다.
 * - 이름과 지난 학년으로만 찾은 학생은 다른 학생일 수 있어, 관리 › 학생 사진에서 사람이 확인한 뒤에 복사한다.
 * - 지난 학년도 폴더는 건드리지 않는다(새 학년도 바꾸기를 되돌려도 예전 사진이 그대로 보인다). 졸업생·전출생 사진도 지우지 않는다.
 * - 짝 목록은 새 학년도 사진 폴더의 CARRY_FILE에 남긴다. 중간에 멈춰도 그 목록으로 이어서 옮긴다
 */
import { Graph } from './graph';
import { pool } from './pool';
import { INyStudent, pairStudents } from './newYear';
import { IPhotoItem, IPhotoListItem, PhotoIndex, RosterCheck, loadPhotoItems, mapPhotos, photoFor, photoListChanged, photoYearPath, rosterCheckOf } from './studentPhotos';
import { PhotoStudent, photoFileName, photoYearFolder } from './photoUpload';
import { readJson, updateJson, writeJson } from './store';

export const CARRY_FILE = '사진 옮기기.json';

/** 같은 학생: 지난 학번·이름(정식 이름) → 새 학번·이름 */
export interface ICarryPair {
  a: string;
  an: string;
  af?: string;
  b: string;
  bn: string;
  /** 이름과 지난 학년으로만 찾음(사람이 확인해야 옮긴다) */
  ask?: boolean;
  /** 확인 결과 다른 학생 */
  no?: boolean;
}

export interface ICarryFile {
  v: 1;
  from: number;
  to: number;
  at: string;
  pairs: ICarryPair[];
}

/** 지금 '학생' 시트와 올린 새 명단에서 같은 학생 짝(지금 시트의 한 학생을 둘 이상이 가리키면 뺀다). nameOf: 새 시트에 적힐 이름 */
export function planCarry(curRows: string[][] | undefined, list: INyStudent[], nameOf?: (s: INyStudent) => string): ICarryPair[] {
  const { cur, curFormal, picks, claims, viaName } = pairStudents(curRows, list, false);
  const out: ICarryPair[] = [];
  list.forEach((s, k) => {
    const i = picks[k];
    if (i < 0 || claims[i] !== 1) return;
    out.push({
      a: cur[i].id,
      an: cur[i].name,
      ...(curFormal[i] ? { af: curFormal[i] } : {}),
      b: s.id,
      bn: (nameOf && nameOf(s)) || s.name,
      ...(viaName[k] ? { ask: true } : {})
    });
  });
  return out;
}

const refOf = (id: string): { grade: number; cls: number; num: number } => ({ grade: Number(id.slice(0, 1)), cls: Number(id.slice(1, 3)), num: Number(id.slice(3)) });

/** 짝 → 지난 학년도 사진 */
export function oldPhotoOf(index: PhotoIndex): (p: ICarryPair) => IPhotoItem | undefined {
  return (p) => photoFor(index, rosterCheckOf([{ ...refOf(p.a), name: p.an, ...(p.af ? { formalName: p.af } : {}) }]), p.a, p.an);
}

export interface ICarryState {
  /** 아직 옮기지 않은 학생(확인이 필요 없거나 확인한 학생) */
  todo: ICarryPair[];
  /** 같은 학생인지 확인할 학생 */
  ask: ICarryPair[];
  /** 지난 사진이 새 학번으로 있는 학생 수 */
  done: number;
}

/** 지금 상태: 지난 사진이 있고 지금 명단에도 그대로 있는 짝만 본다. 새 학번에 이미 사진이 있으면 끝난 것(그 사진을 덮지 않음) */
export function carryState(pairs: ICarryPair[], old: PhotoIndex, now: PhotoIndex, ok: RosterCheck): ICarryState {
  const st: ICarryState = { todo: [], ask: [], done: 0 };
  const from = oldPhotoOf(old);
  pairs.forEach((p) => {
    if (p.no || !ok(p.b, p.bn) || !from(p)) return;
    if (photoFor(now, ok, p.b, p.bn)) st.done++;
    else (p.ask ? st.ask : st.todo).push(p);
  });
  return st;
}

const locOf = (driveId: string, year: number): { driveId: string; path: string } => ({ driveId, path: photoYearPath(year) });

const carryOf = (f: ICarryFile | undefined, year: number): ICarryFile | undefined => (f && f.to === year && Number(f.from) > 0 && Array.isArray(f.pairs) ? f : undefined);

/** 남겨 둔 짝 목록(없거나 이 학년도 것이 아니면 undefined) */
export async function loadCarry(graph: Graph, driveId: string, year: number): Promise<ICarryFile | undefined> {
  return carryOf(await readJson<ICarryFile>(graph, locOf(driveId, year), CARRY_FILE), year);
}

/** 확인 결과 적기: 다시 읽어 그 학생만 고친다(다른 관리자가 함께 확인해도 덮지 않게) */
export async function decideCarry(graph: Graph, driveId: string, year: number, ids: string[], same: boolean): Promise<ICarryFile | undefined> {
  const saved = await updateJson<ICarryFile>(graph, locOf(driveId, year), CARRY_FILE, (cur) => {
    const f = carryOf(cur, year);
    return (
      f && {
        ...f,
        pairs: f.pairs.map((p) => {
          if (ids.indexOf(p.b) < 0) return p;
          if (!same) return { ...p, no: true };
          const next: ICarryPair = { ...p };
          delete next.ask;
          delete next.no;
          return next;
        })
      }
    );
  });
  return carryOf(saved, year);
}

/** 짝의 사진을 새 학년도 폴더로 복사(원본 크기 그대로). 한 장이 실패해도 나머지는 계속한다 */
export async function copyPhotos(graph: Graph, driveId: string, year: number, pairs: ICarryPair[], old: PhotoIndex, onStep?: (done: number) => void): Promise<{ ok: number; failed: number }> {
  let ok = 0;
  let failed = 0;
  const from = oldPhotoOf(old);
  try {
    const folder = await photoYearFolder(graph, driveId, year);
    await pool(pairs, 4, async (p) => {
      const item = from(p);
      try {
        if (!item) throw new Error('없음');
        const data = await graph.call<ArrayBuffer>('GET', `/drives/${driveId}/items/${item.id}/content`, undefined, undefined, undefined, true);
        if (!data || !data.byteLength) throw new Error('빈 파일');
        const ext = item.type === 'image/png' ? '.png' : '.jpg';
        await graph.uploadIn(driveId, folder, photoFileName(p.b, p.bn).replace(/\.jpg$/, ext), data, 'replace');
        ok++;
      } catch {
        failed++;
      }
      if (onStep) onStep(ok + failed);
    });
  } finally {
    photoListChanged(driveId, year);
  }
  return { ok, failed };
}

export interface ICarryResult {
  ok: number;
  failed: number;
  ask: number;
}

/**
 * 새 학년도 바꾸기가 끝난 바로 뒤: 짝 목록을 남기고 확인이 필요 없는 학생 사진을 옮긴다.
 * 지난 학년도 사진이 한 장도 없으면(사진을 쓰지 않는 학교) 아무것도 하지 않고 undefined
 */
export async function carryPhotos(graph: Graph, driveId: string, from: number, to: number, pairs: ICarryPair[], onStep?: (text: string) => void): Promise<ICarryResult | undefined> {
  const old = mapPhotos(await loadPhotoItems(graph, driveId, from));
  const have = oldPhotoOf(old);
  const mine = pairs.filter((p) => !!have(p));
  if (!mine.length) return undefined;
  await photoYearFolder(graph, driveId, to);
  await writeJson(graph, locOf(driveId, to), CARRY_FILE, { v: 1, from, to, at: new Date().toISOString(), pairs: mine } as ICarryFile);
  const now: IPhotoListItem[] = await loadPhotoItems(graph, driveId, to);
  const st = carryState(mine, old, mapPhotos(now), rosterCheckOf(mine.map((p): PhotoStudent => ({ ...refOf(p.b), name: p.bn }))));
  const r = await copyPhotos(graph, driveId, to, st.todo, old, (n) => onStep && onStep(`학생 사진을 새 학번으로 옮기는 중…(${n}/${st.todo.length})`));
  return { ok: r.ok + st.done, failed: r.failed, ask: st.ask.length };
}

