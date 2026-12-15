import { IAppConfig, IAppSettings, LEGACY_CONFIG_VALUES, STUDENT_FILE_NAME, fileLink, isLegacyFile } from './config';
import { shortStamp } from './dates';
import { Graph, IDriveItem } from './graph';

/**
 * 예전 학생 파일이 통합 자료로 바꾼 뒤에 고쳐졌는지 알아보기(R8F-3, 알아보기 전용).
 * 앱 2.4.0을 운영에 올린 뒤에도 예전 SharePoint 페이지(앱 2.3.6)와 예전 실행기(v11)는 예전 학생 파일을 고칠 수 있다.
 * 그 내용은 통합 자료에 들어가지 않으므로, 관리자에게 어느 파일이 언제 누구에게 고쳐졌는지만 알린다.
 * 파일 내용은 받지 않고(이름·고친 때·고친 분만), 고치거나 옮기거나 지우지 않는다.
 */

/** 통합 자료로 바꾼 때: 앱 2.4.0 운영 배포(2026-12-15 15:31, 한국 시각). 이 뒤에 고친 예전 파일만 알린다 */
export const LEGACY_SWITCH_AT = '2026-12-15T15:31:00+09:00';

/** 예전 앱(2.3.6)이 기본 경로로 읽고 쓰던 학생 파일('문서' 기준 경로): 옛 값 목록의 첫 엑셀 파일 */
export const LEGACY_STUDENT_PATH: string = LEGACY_CONFIG_VALUES.filter((v) => /\.xlsx$/i.test(v) && v.indexOf(STUDENT_FILE_NAME) < 0)[0] || '';

export interface ILegacyEdit {
  name: string;
  webUrl?: string;
  at: string;
  by?: string;
}

const whoOf = (it: IDriveItem): string | undefined => {
  const u = it.lastModifiedBy && it.lastModifiedBy.user;
  return (u && (u.displayName || u.email)) || undefined;
};

/** 바꾼 뒤에 고친 파일만(가장 늦게 고친 것부터). since는 바꾼 때(바꿀 수 있게) */
export function legacyEditsOf(items: (IDriveItem | undefined)[], since: string = LEGACY_SWITCH_AT): ILegacyEdit[] {
  const t0 = Date.parse(since);
  const seen: { [k: string]: boolean } = {};
  const out: ILegacyEdit[] = [];
  items.forEach((it) => {
    if (!it || !it.lastModifiedDateTime || seen[it.id]) return;
    seen[it.id] = true;
    const t = Date.parse(it.lastModifiedDateTime);
    if (!(t > t0)) return;
    out.push({ name: it.name, webUrl: it.webUrl, at: it.lastModifiedDateTime, ...(whoOf(it) ? { by: whoOf(it) } : {}) });
  });
  return out.sort((a, b) => Date.parse(b.at) - Date.parse(a.at));
}

/** 관리 첫 화면 막대 글(없으면 undefined) */
export function legacyEditText(edits: ILegacyEdit[], since: string = LEGACY_SWITCH_AT): string | undefined {
  if (!edits.length) return undefined;
  const list = edits.map((e) => `'${e.name}' ${shortStamp(new Date(e.at))}${e.by ? `(고친 분: ${e.by})` : ''}`).join(', ');
  return (
    `예전 학생 파일이 통합 자료로 바꾼 뒤(${shortStamp(new Date(since))})에 고쳐졌습니다: ${list}. ` +
    '예전 SharePoint 페이지(앱 2.3.6)의 학적 화면이나 예전 실행기(v11)의 학생 명단 맞추기, 또는 누가 손으로 고친 것일 수 있습니다. ' +
    `이 앱은 예전 파일을 읽거나 고치지 않으므로(이름과 고친 때만 확인), 그 사이 바뀐 학생(전입·전출 등)이 '${STUDENT_FILE_NAME.replace(/\.xlsx$/, '')}'에는 들어가지 않았을 수 있습니다. ` +
    '예전 파일에서 바뀐 내용을 확인해 학생 통합 자료에 다시 반영해 주세요. 예전 파일은 옮기거나 지우지 않아도 됩니다.'
  );
}

const ITEM_SELECT = '$select=id,name,webUrl,lastModifiedDateTime,lastModifiedBy,parentReference';

/** 항목 id로 읽은 파일이 예전 파일일 때만(이름·폴더로 알아봄) */
async function legacyById(graph: Graph, driveId: string, itemId: string): Promise<IDriveItem | undefined> {
  const it = await graph.call<IDriveItem & { parentReference?: { path?: string } }>('GET', `/drives/${driveId}/items/${itemId}?${ITEM_SELECT}`);
  const raw = (it.parentReference && it.parentReference.path) || '';
  let dir = raw.replace(/^.*?root:/, '');
  try {
    dir = decodeURIComponent(dir);
  } catch {
    // 그대로
  }
  return isLegacyFile(it.name, dir) ? it : undefined;
}

/**
 * 예전 학생 파일 후보를 찾아 바꾼 뒤에 고친 것만 돌려준다. 후보: ① 예전 기본 경로 ② 관리 › 파일·연결에 남은 학생 파일 링크가 예전 파일이면 그것
 * ③ 실행기 설정(예전 페이지가 저장했으면 예전 파일)의 학생 파일. 하나를 못 읽어도 나머지는 본다
 */
export async function findLegacyEdits(
  graph: Graph,
  cfg: IAppConfig,
  settings: IAppSettings,
  rosterDriveId: string,
  runnerRoster?: { driveId?: string; itemId?: string },
  since: string = LEGACY_SWITCH_AT
): Promise<ILegacyEdit[]> {
  const jobs: Promise<IDriveItem | undefined>[] = [];
  if (LEGACY_STUDENT_PATH && rosterDriveId) jobs.push(graph.getItemByPath(rosterDriveId, LEGACY_STUDENT_PATH));
  const link = (fileLink(cfg, settings, 'roster') || '').trim();
  if (link)
    jobs.push(
      graph.resolveShare(link).then((s) => (isLegacyFile(s.name, s.parentPath) ? legacyById(graph, s.driveId, s.id) : undefined))
    );
  if (runnerRoster && runnerRoster.driveId && runnerRoster.itemId) jobs.push(legacyById(graph, runnerRoster.driveId, runnerRoster.itemId));
  const items = await Promise.all(jobs.map((j) => j.catch(() => undefined)));
  return legacyEditsOf(items, since);
}
