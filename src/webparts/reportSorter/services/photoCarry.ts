/**
 * 새 학년도에 재학생 사진 옮기기.
 *
 * 새 학년도 바꾸기로 학생 명단이 바뀌면 학번이 모두 달라진다. 같은 학생을 센스쿨 계정과 같은 규칙(newYear.pairStudents:
 * 지난 학번·지난 계정·MS 계정 → 이름과 지난 학년)으로 찾아, 지난 학년도 폴더의 사진을 새 학년도 폴더에 '새학번_이름.jpg'로 복사한다.
 * - 이름과 지난 학년으로만 찾은 학생은 다른 학생일 수 있어, 관리 › 학생 사진에서 사람이 확인한 뒤에 복사한다.
 * - 지난 학년도 폴더는 건드리지 않는다(새 학년도 바꾸기를 되돌려도 예전 사진이 그대로 보인다). 졸업생·전출생 사진도 지우지 않는다.
 * - 짝 목록은 새 학년도 사진 폴더의 CARRY_FILE에 남긴다. 중간에 멈춰도 그 목록으로 이어서 옮긴다
 */
import { Graph, friendlyError } from './graph';
import { pool } from './pool';
import { INyStudent, pairStudents } from './newYear';
import { prevIdOf, prevMailOf } from './studentAccounts';
import { sameStudentName } from './studentName';
import { IPhotoItem, IPhotoListItem, PhotoIndex, RosterCheck, loadPhotoItems, mapPhotos, photoFor, photoIdOf, photoListChanged, photoYearPath, rosterCheckOf } from './studentPhotos';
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

/** 올린 줄의 '지난 학번'(없으면 '지난 계정' 26_10103@… 속 학번) */
const lastIdOf = (s: INyStudent): string => prevIdOf(s) || (/^\d{2}_(\d{5})@/.exec(prevMailOf(s)) || ['', ''])[1];

/**
 * 지금 '학생' 시트와 올린 새 명단에서 같은 학생 짝(지금 시트의 한 학생을 둘 이상이 가리키면 뺀다). nameOf: 새 시트에 적힐 이름.
 * sameYear: 같은 학년도 명단을 다시 올림(임시 → 확정). 학번이 바뀐 학생만 짝으로 둔다.
 * last: 올해 처음 바꿀 때 남긴 짝 목록(지난해 학번 → 임시 학번). 확정 명단의 '지난 학번'에는 보통 지난해 학번이 적혀 있어, 지금 시트에서 못 찾으면 이것으로 잇는다
 */
export function planCarry(curRows: string[][] | undefined, list: INyStudent[], nameOf?: (s: INyStudent) => string, sameYear: boolean = false, last?: ICarryPair[]): ICarryPair[] {
  const { cur, curFormal, picks, claims, viaName } = pairStudents(curRows, list, sameYear);
  if (sameYear && last) {
    list.forEach((s, k) => {
      const id = picks[k] < 0 && lastIdOf(s);
      const p = id ? last.filter((x) => x.a === id && !x.ask && !x.no && sameStudentName({ name: x.bn, formalName: x.af }, s.name))[0] : undefined;
      if (!p) return;
      cur.forEach((c, i) => {
        if (c.id !== p.b || !sameStudentName({ name: c.name, formalName: curFormal[i] }, s.name)) return;
        picks[k] = i;
        claims[i] = (claims[i] || 0) + 1;
      });
    });
  }
  const out: ICarryPair[] = [];
  list.forEach((s, k) => {
    const i = picks[k];
    if (i < 0 || claims[i] !== 1 || (sameYear && cur[i].id === s.id)) return;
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

/**
 * 같은 학년도 명단을 다시 올릴 때 이름과 학년은 같은데 같은 학생인지 알 수 없어 사진을 옮기지 않는 학생(지금 시트 쪽).
 * pairs: planCarry가 찾은 짝
 */
export function carryUnsure(curRows: string[][] | undefined, list: INyStudent[], pairs: ICarryPair[]): ICarryPair[] {
  const { cur, curFormal, picks, claims } = pairStudents(curRows, list, true);
  const left = list.filter((s, k) => picks[k] < 0 && !pairs.some((p) => p.b === s.id));
  const out: ICarryPair[] = [];
  cur.forEach((c, i) => {
    if (claims[i] === 1 || pairs.some((p) => p.a === c.id)) return;
    const s = left.filter((x) => x.grade === c.grade && sameStudentName({ name: c.name, formalName: curFormal[i] }, x.name))[0];
    if (s) out.push({ a: c.id, an: c.name, ...(curFormal[i] ? { af: curFormal[i] } : {}), b: s.id, bn: s.name });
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
    // 그 학생의 짝이 없으면 쓰지 않는다(사진 지우기·옮기기에서도 부르므로)
    if (!f || !f.pairs.some((p) => ids.indexOf(p.b) >= 0)) return undefined;
    return {
      ...f,
      pairs: f.pairs.map((p) => {
        if (ids.indexOf(p.b) < 0) return p;
          if (!same) return { ...p, no: true };
          const next: ICarryPair = { ...p };
          delete next.ask;
          delete next.no;
          return next;
        })
    };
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
 * 지난 학년도 사진이 한 장도 없으면(사진을 쓰지 않는 학교) 아무것도 하지 않고 undefined.
 * from과 to가 같으면(같은 학년도 명단을 다시 올려 번호가 바뀜) 같은 폴더에 새 학번 이름으로 복사한다.
 * 앞 파일은 남겨 바꾸기를 되돌려도 사진이 보이고, 지난 학년도 짝 목록(CARRY_FILE)은 건드리지 않는다
 */
export async function carryPhotos(graph: Graph, driveId: string, from: number, to: number, pairs: ICarryPair[], onStep?: (text: string) => void): Promise<ICarryResult | undefined> {
  const old = mapPhotos(await loadPhotoItems(graph, driveId, from));
  const have = oldPhotoOf(old);
  const mine = pairs.filter((p) => !!have(p));
  if (!mine.length) return undefined;
  if (from !== to) {
    await photoYearFolder(graph, driveId, to);
    await writeJson(graph, locOf(driveId, to), CARRY_FILE, { v: 1, from, to, at: new Date().toISOString(), pairs: mine } as ICarryFile);
  }
  // 같은 학년도면 이름 없는 '학번.jpg'는 그 번호를 쓰던 다른 학생 사진일 수 있어 새 학번 사진으로 세지 않는다
  const now: IPhotoListItem[] = (await loadPhotoItems(graph, driveId, to)).filter((x) => from !== to || !photoIdOf(x.name));
  const st = carryState(mine, old, mapPhotos(now), rosterCheckOf(mine.map((p): PhotoStudent => ({ ...refOf(p.b), name: p.bn }))));
  const r = await copyPhotos(graph, driveId, to, st.todo, old, (n) => onStep && onStep(`학생 사진을 새 학번으로 옮기는 중…(${n}/${st.todo.length})`));
  return { ok: r.ok + st.done, failed: r.failed, ask: st.ask.length };
}

/** 옮길 것: 지난 학년도(같은 학년도면 from = to)와 짝 */
export interface IPhotoMoves {
  from: number;
  to: number;
  pairs: ICarryPair[];
}

/**
 * 바꾸기 결과 화면에 보일 말까지 함께(오류를 던지지 않음).
 * again: 관리 › 학생 사진에서 이어서 옮길 수 없어(짝 목록이 남지 않았을 수 있음) 이 화면의 '사진 다시 옮기기'로 다시 해야 한다
 */
export async function carryWithNote(graph: Graph, driveId: string, m: IPhotoMoves, onStep?: (text: string) => void): Promise<{ done: string[]; warnings: string[]; again: boolean }> {
  const done: string[] = [];
  const warnings: string[] = [];
  let again = false;
  try {
    const c = await carryPhotos(graph, driveId, m.from, m.to, m.pairs, onStep);
    if (c && c.ok) done.push(`재학생 사진 ${c.ok}장을 새 학번으로 옮겼습니다.`);
    if (c && c.failed) {
      again = m.from === m.to;
      warnings.push(`학생 사진 ${c.failed}장을 옮기지 못했습니다. ${again ? "아래 '사진 다시 옮기기'를 눌러 주세요." : "앱을 새로 연 뒤 관리 › 학생 사진에서 '이어서 옮기기'를 눌러 주세요."}`);
    }
    if (c && c.ask) warnings.push(`학생 ${c.ask}명은 이름과 학년으로만 찾아 사진을 아직 옮기지 않았습니다. 앱을 새로 연 뒤 관리 › 학생 사진에서 같은 학생인지 확인해 주세요.`);
  } catch (e) {
    again = true;
    warnings.push(`학생 사진을 새 학번으로 옮기지 못했습니다(지난 사진은 그대로 있음). 이 화면을 닫기 전에 아래 '사진 다시 옮기기'를 눌러 주세요(닫았으면 바꾸기 전으로 되돌린 뒤 다시 바꾸면 옮깁니다). ${friendlyError(e)}`);
  }
  return { done, warnings, again };
}
