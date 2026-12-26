import { Graph, friendlyError } from './graph';
import { IStoreLocation } from './store';
import { ATTEND_SHEET, IAttend, IAttendLog, attendRows, readAttendRows } from './attend';
import { DetailOk, DetailRead, SAVE_READ_WAITS, readDetailForSave } from './myClassStore';

/**
 * 출결 기록 저장: 담임·관리자만 여는 반 파일('학생 상세 {학년}-{반}.xlsx')의 '출결' 시트만 바꾸고 나머지 시트는 읽은 그대로 다시 쓴다.
 * 파일이 없으면 만들지 않는다: 반 파일은 관리자가 화면을 열 때 담임·관리자로 잠그므로, 담임이 새로 만들면 그 전까지 다른 선생님이 사유를 볼 수 있다.
 * 담임이 봐야 할 건강 정보라 다른 곳(사용 기록·앱 설정·편의 기능 API)에는 두지 않는다.
 */
export const attendLogOf = (d: DetailRead | undefined): IAttendLog =>
  readAttendRows(d && d.state === 'ok' ? ((d.others || []).filter((x) => x.name === ATTEND_SHEET)[0] || { rows: undefined }).rows : undefined);

export const ATTEND_NO_FILE = '우리 반 학생 정보 파일이 아직 없거나 열 권한이 없어 기록은 남기지 못했습니다. 관리자가 우리 반 학생 정보를 올리면 기록도 남습니다. 서류 받기와 선생님께 알리기는 지금도 쓸 수 있습니다.';
/** 아직 읽는 중이거나 읽다가 실패했을 때(파일이 없는 것과 다름) */
export const ATTEND_NOT_READ = '우리 반 학생 정보 파일을 아직 읽지 못했습니다. 잠시 뒤 다시 눌러 주세요.';

export interface IAttendSaveCtx {
  graph: Graph;
  loc: IStoreLocation;
  year: number;
  grade: number;
  cls: number;
  /** 화면에 있는 자료 */
  detail?: DetailRead;
  save: (latest: DetailOk) => Promise<void>;
  waits?: number[];
}

/** 최신 파일을 다시 읽어 fn을 적용해 저장. 방금 저장한 줄이 아직 안 읽히거나 그사이 고쳐졌으면 잠시 뒤 다시 해 본다 */
export async function saveAttendLog(c: IAttendSaveCtx, fn: (list: IAttend[]) => IAttend[]): Promise<void> {
  if (!c.detail) throw new Error(ATTEND_NOT_READ);
  if (c.detail.state !== 'ok') throw new Error(ATTEND_NO_FILE);
  const seen = attendLogOf(c.detail).list.map((a) => a.key);
  const waits = c.waits || SAVE_READ_WAITS;
  for (let i = 0; ; i++) {
    const latest = await readDetailForSave(c.graph, c.loc, c.year, c.grade, c.cls, 'counsel', c.detail, c.waits);
    if (latest.state !== 'ok') throw new Error(ATTEND_NO_FILE);
    const log = attendLogOf(latest);
    if (log.broken) throw new Error(`학생 정보 파일의 '${ATTEND_SHEET}' 시트 머리글을 알아볼 수 없어 덮어쓰지 않았습니다. 파일을 열어 그 시트를 확인해 주세요.`);
    const stale = seen.some((k) => !log.list.some((a) => a.key === k));
    if (!stale || i >= waits.length) {
      const others = (latest.others || []).filter((x) => x.name !== ATTEND_SHEET).concat({ name: ATTEND_SHEET, rows: attendRows({ ...log, list: fn(log.list) }) });
      try {
        await c.save({ ...latest, others });
        return;
      } catch (e) {
        if (i >= waits.length || friendlyError(e).indexOf('그사이') < 0) throw e;
      }
    }
    await new Promise((resolve) => setTimeout(resolve, waits[i]));
  }
}
