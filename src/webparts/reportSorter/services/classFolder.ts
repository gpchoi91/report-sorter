import { Graph } from './graph';
import { IHomeroom, classFolderName, currentSchoolYear, toClassCode, yearFolderName } from './classify';
import { nameBase, normName } from './names';

/** 같은 반 번호로 시작하는 폴더들(담임 이름만 다른 폴더). 이름순 */
export function sameClassFolders(names: string[], hr: IHomeroom): string[] {
  const code = toClassCode(hr.grade, hr.cls);
  return names.filter((n) => n === code || n.indexOf(`${code}(`) === 0).sort();
}

/**
 * 학년반 폴더 이름에는 담임 이름이 들어 있다: '104(최가상)'.
 * 학기 중 담임이 바뀌면 새 이름 폴더가 생겨 예전 보고서가 안 보이므로,
 * 지금 이름의 폴더가 없으면 같은 반 번호('104(' 또는 '104')로 시작하는 기존 폴더를 쓴다.
 */
export function pickClassFolder(names: string[], hr: IHomeroom, allowOld: boolean = true, created?: { [name: string]: string }): string {
  const want = classFolderName(hr);
  if (names.indexOf(want) >= 0) return want;
  // 여럿이면 가장 나중에 만든 폴더(만든 때를 모르면 이름순 마지막, U-14: 이름순 마지막이 예전 담임 폴더일 수 있음)
  const newest = (list: string[]): string => {
    if (!created || !list.every((n) => created[n])) return list[list.length - 1];
    return list.slice().sort((a, b) => String(created[a] || '').localeCompare(String(created[b] || '')) || a.localeCompare(b))[list.length - 1];
  };
  // 담임 명단에 괄호('김영수(국어)')를 넣어도 같은 담임의 폴더('103(김영수)')를 그대로 쓴다
  const mine = sameClassFolders(names, hr).filter((n) => sameFolderTeacher(n, hr));
  if (mine.length) return newest(mine);
  if (!allowOld) return want;
  const same = sameClassFolders(names, hr);
  return same.length ? newest(same) : want;
}

const cache = new Map<string, Promise<{ names: string[]; created: { [name: string]: string } }>>();

/** 학년도 폴더의 하위 폴더 이름과 만든 때(한 번 읽으면 잠시 기억) */
async function yearChildren(graph: Graph, driveId: string, root: string, year: number): Promise<{ names: string[]; created: { [name: string]: string } }> {
  const key = `${driveId}|${root}|${year}`;
  let p = cache.get(key);
  if (!p) {
    p = (async () => {
      const folder = await graph.getItemByPath(driveId, `${root}/${yearFolderName(year)}`);
      if (!folder) return { names: [], created: {} };
      const kids = (await graph.listChildren(driveId, folder.id)).filter((k) => k.folder);
      // 만든 때는 따로 읽는다(못 읽으면 예전처럼 이름순)
      const created: { [name: string]: string } = {};
      try {
        let next: string | undefined = `/drives/${driveId}/items/${folder.id}/children?$top=200&$select=name,folder,createdDateTime`;
        while (next) {
          const page: { value?: { name: string; folder?: unknown; createdDateTime?: string }[]; '@odata.nextLink'?: string } = await graph.call('GET', next);
          ((page && page.value) || []).forEach((k) => k && k.folder && k.createdDateTime && (created[k.name] = k.createdDateTime));
          next = page && page['@odata.nextLink'];
        }
      } catch {
        // 이름순으로
      }
      return { names: kids.map((k) => k.name), created: Object.keys(created).length ? created : {} };
    })();
    cache.set(key, p);
    // 새 폴더가 생길 수 있으니 1분 뒤 잊는다
    const t = setTimeout(() => cache.delete(key), 60000) as unknown as { unref?: () => void };
    if (t && t.unref) t.unref();
    p.catch(() => cache.delete(key));
  }
  return p;
}

/** 이 반 보고서 폴더의 전체 경로(루트/학년도/학년반 폴더) */
export async function classFolderPath(graph: Graph, driveId: string, root: string, year: number, hr: IHomeroom): Promise<string> {
  // 목록을 못 읽으면(일시 장애) 새 폴더를 만들지 않도록 오류를 그대로 낸다
  const { names, created } = await yearChildren(graph, driveId, root, year);
  // 같은 반 번호의 다른 폴더로 이어 쓰는 것은 올해만(지난 학년도의 같은 반은 다른 학생들)
  return `${root}/${yearFolderName(year)}/${pickClassFolder(names, hr, year === currentSchoolYear(), created)}`;
}

/** 반 폴더 이름 '203(김옛날)'에서 담임 이름. 괄호가 없으면 '' */
export function folderTeacher(name: string): string {
  // 첫 '(' 뒤 전체에서 마지막 ')'를 뗀다: '103(김영수(국어))' → '김영수(국어)'
  const m = /^[^(]*\((.*)\)\s*$/.exec(normName(name));
  return m ? m[1].trim() : '';
}

/** 반 폴더의 담임과 명단 담임이 괄호를 뗀 이름으로 같은가('103(김영수)' ↔ '김영수(국어)') */
export function sameFolderTeacher(folder: string, hr: IHomeroom): boolean {
  const t = nameBase(folderTeacher(folder));
  return !!t && t === nameBase(hr.teacherName);
}

/** 학년도 경계(1~2월): 학년도는 아직 지난 해인데 명단은 새 학년도로 고쳤을 수 있는 때(3회차 C4) */
export function isYearBoundary(now: Date = new Date()): boolean {
  return now.getMonth() + 1 <= 2;
}

/**
 * 학년도 폴더의 반 폴더 담임과 명단의 지금 담임이 다른 반(3회차 C4).
 * 명단 담임 이름의 폴더가 없고 같은 반 번호의 다른 담임 이름 폴더만 있는 반. 반 순서대로
 */
export function rosterMismatches(names: string[], homerooms: IHomeroom[]): { hr: IHomeroom; folder: string }[] {
  const out: { hr: IHomeroom; folder: string }[] = [];
  homerooms
    .slice()
    .sort((a, b) => a.grade - b.grade || a.cls - b.cls)
    .forEach((hr) => {
      if (names.indexOf(classFolderName(hr)) >= 0) return;
      if (sameClassFolders(names, hr).some((n) => sameFolderTeacher(n, hr))) return;
      const same = sameClassFolders(names, hr).filter((n) => folderTeacher(n));
      if (same.length) out.push({ hr, folder: same[same.length - 1] });
    });
  return out;
}
