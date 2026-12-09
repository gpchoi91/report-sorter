import { Graph } from './graph';
import { IHomeroom, classFolderName, currentSchoolYear, toClassCode, yearFolderName } from './classify';

/** 같은 반 번호로 시작하는 폴더들(담임 이름만 다른 폴더). 이름순 */
export function sameClassFolders(names: string[], hr: IHomeroom): string[] {
  const code = toClassCode(hr.grade, hr.cls);
  return names.filter((n) => n === code || n.indexOf(`${code}(`) === 0).sort();
}

/**
 * 학년반 폴더 이름에는 담임 이름이 들어 있다: '104(최기쁨)'.
 * 학기 중 담임이 바뀌면 새 이름 폴더가 생겨 예전 보고서가 안 보이므로,
 * 지금 이름의 폴더가 없으면 같은 반 번호('104(' 또는 '104')로 시작하는 기존 폴더를 쓴다.
 */
export function pickClassFolder(names: string[], hr: IHomeroom, allowOld: boolean = true): string {
  const want = classFolderName(hr);
  if (names.indexOf(want) >= 0 || !allowOld) return want;
  const same = sameClassFolders(names, hr);
  return same.length ? same[same.length - 1] : want;
}

const cache = new Map<string, Promise<string[]>>();

/** 학년도 폴더의 하위 폴더 이름(한 번 읽으면 잠시 기억) */
async function yearChildren(graph: Graph, driveId: string, root: string, year: number): Promise<string[]> {
  const key = `${driveId}|${root}|${year}`;
  let p = cache.get(key);
  if (!p) {
    p = (async () => {
      const folder = await graph.getItemByPath(driveId, `${root}/${yearFolderName(year)}`);
      if (!folder) return [];
      const kids = await graph.listChildren(driveId, folder.id);
      return kids.filter((k) => k.folder).map((k) => k.name);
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
  const names = await yearChildren(graph, driveId, root, year);
  // 같은 반 번호의 다른 폴더로 이어 쓰는 것은 올해만(지난 학년도의 같은 반은 다른 학생들)
  return `${root}/${yearFolderName(year)}/${pickClassFolder(names, hr, year === currentSchoolYear())}`;
}
