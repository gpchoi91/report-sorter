import { Graph, inWorkbookSession } from './graph';
import { DEFAULT_CONFIG, FILE_LABEL, IAppConfig, IAppData, configSheet, fileLink, missingSheetText, sheetOf } from './config';
import { currentSchoolYear, toStudentId } from './classify';
import { colName, rangeStart } from './enrollment';
import { rosterYearOf } from './myClass';
import { joinClubCell, splitClubCell } from './roster';
import type { IClubMember } from './clubEdit';

/**
 * 동아리 편성의 자리(통합 자료): 지금 명단 학년도의 동아리는 학생 통합 자료 '학생' 시트의 '동아리' 칸이다.
 * 동아리 목록(담당 교사·수업 위치)은 앱 설정 폴더 파일 그대로. 지난 학년도는 앱 설정 폴더의 옛 파일을 읽는다.
 * 학생은 학번(없으면 학년·반·번호)으로 찾고, 이름만으로는 찾지 않는다. 한 학생이 두 동아리면 한 칸에 ', '로 잇는다.
 */

type Cell = string | number | boolean | null | undefined;

/** '학생' 시트에서 읽은 학생 한 줄 */
export interface IClubSheetRow {
  /** 엑셀 줄 번호(1부터) */
  row: number;
  id: string;
  name: string;
  /** 지금 동아리 칸 글자(그대로) */
  club: string;
}

export interface IClubRosterRead {
  members: IClubMember[];
  warnings: string[];
  rows: IClubSheetRow[];
  sheet: string;
  /** 동아리 칸 열(0 = A). 없으면 -1 */
  col: number;
  driveId: string;
  itemId: string;
}

export interface IClubRoster {
  /** '학생' 시트가 담고 있는 학년도(3·4월 아직 새 명단을 올리기 전이면 지난 학년도) */
  year: number;
  read(): Promise<IClubRosterRead>;
  /**
   * members(학생마다 동아리 한 줄씩, 전체)대로 동아리 칸을 고친다. 바뀌는 칸만 쓴다.
   * base를 읽은 뒤 그 칸이나 그 줄 학생이 바뀌었으면 쓰지 않고 오류. 시트에 없는 학생이 있어도 쓰지 않고 오류
   */
  write(base: IClubRosterRead, members: IClubMember[], opts?: { skipMissing?: boolean }): Promise<{ changed: number; missing: IClubMember[] }>;
}

const str = (v: Cell): string => (v === undefined || v === null ? '' : String(v).trim());
const key = (v: string): string => v.replace(/\s/g, '');
const sameName = (a: string, b: string): boolean => key(a) === key(b);
const CLUB_HEAD = ['동아리', '동아리명'].map(key);

/** '학생' 시트 줄(앱이 읽은 모양, 0부터)에서 학생 줄과 동아리 칸 열을 찾는다. 머리글이 없으면 undefined */
export function readClubColumn(rows: Cell[][]): { col: number; list: IClubSheetRow[] } | undefined {
  for (let h = 0; h < Math.min(rows.length, 30); h++) {
    const H = (rows[h] || []).map((v) => key(str(v)));
    const at = (...n: string[]): number => {
      for (const x of n) {
        const i = H.indexOf(key(x));
        if (i >= 0) return i;
      }
      return -1;
    };
    const nm = at('이름', '성명');
    const ii = at('학번');
    const gi = at('학년');
    const ci = at('반');
    const ni = at('번호');
    if (nm < 0 || (ii < 0 && (gi < 0 || ci < 0 || ni < 0))) continue;
    const col = H.findIndex((x) => CLUB_HEAD.indexOf(x) >= 0);
    const list: IClubSheetRow[] = [];
    const num = (v: Cell): number => {
      const m = /\d+/.exec(str(v));
      return m ? Number(m[0]) : NaN;
    };
    for (let r = h + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      const name = str(row[nm]);
      if (!name) continue;
      let g = gi >= 0 ? num(row[gi]) : NaN;
      let c = ci >= 0 ? num(row[ci]) : NaN;
      let n = ni >= 0 ? num(row[ni]) : NaN;
      const m = ii >= 0 ? /^(\d)(\d{2})(\d{2})$/.exec(key(str(row[ii]))) : null;
      if (m && (isNaN(g) || isNaN(c) || isNaN(n))) {
        g = Number(m[1]);
        c = Number(m[2]);
        n = Number(m[3]);
      }
      if (!(g >= 1 && g <= 3) || !(c >= 1) || !(n >= 1)) continue;
      list.push({ row: r + 1, id: toStudentId({ grade: g, cls: c, num: n }), name, club: col >= 0 ? str(row[col]) : '' });
    }
    return { col, list };
  }
  return undefined;
}

/** 시트 줄 → 학생 동아리 편성(한 칸에 두 동아리면 두 줄) */
export function clubMembersOf(list: IClubSheetRow[]): IClubMember[] {
  const out: IClubMember[] = [];
  list.forEach((s) => splitClubCell(s.club).forEach((club) => out.push({ id: s.id, name: s.name, club })));
  return out;
}

/** 쓸 칸 계산(순수 함수): 학번이 같은 줄, 둘 이상이면 이름까지 같은 줄. 못 찾은 학생은 missing */
export function planClubCells(list: IClubSheetRow[], members: IClubMember[]): { changes: { row: IClubSheetRow; text: string }[]; missing: IClubMember[] } {
  const want = new Map<IClubSheetRow, string[]>();
  const missing: IClubMember[] = [];
  members.forEach((m) => {
    let at = list.filter((s) => s.id === m.id);
    if (at.length > 1) at = at.filter((s) => sameName(s.name, m.name));
    if (at.length !== 1 || !sameName(at[0].name, m.name)) {
      missing.push(m);
      return;
    }
    const cur = want.get(at[0]) || [];
    cur.push(m.club);
    want.set(at[0], cur);
  });
  const changes: { row: IClubSheetRow; text: string }[] = [];
  list.forEach((s) => {
    const text = joinClubCell(want.get(s) || []);
    if (text !== joinClubCell(splitClubCell(s.club))) changes.push({ row: s, text });
  });
  return { changes, missing };
}

const safeText = (v: string): string => (/^[=+\-@]/.test(v) ? `'${v}` : v);

/**
 * 학생 통합 자료 '학생' 시트를 동아리 자리로 쓰는 것. year는 앱 설정의 새 학년도 바꾸기 기록으로 정한다(우리 반과 같게).
 */
export function studentClubRoster(graph: Graph, cfg: IAppConfig, data: Pick<IAppData, 'rosterDriveId' | 'settings'>, now: Date = new Date()): IClubRoster {
  const ny = data.settings.newYear;
  const ry = rosterYearOf(ny && Array.isArray(ny.history) ? ny.history : [], currentSchoolYear(now), now);
  const year = ry.stale !== undefined ? ry.stale : ry.year;
  const item = async (): Promise<{ driveId: string; id: string }> => {
    const link = fileLink(cfg, data.settings, 'roster');
    if (link) {
      const it = await graph.resolveShare(link);
      return { driveId: it.driveId, id: it.id };
    }
    const it = await graph.getItemByPath(data.rosterDriveId, cfg.rosterFilePath);
    if (!it) throw new Error(`${FILE_LABEL.roster} 파일을 찾지 못했습니다(${cfg.rosterFilePath}).`);
    return { driveId: data.rosterDriveId, id: it.id };
  };
  const wsPath = async (ref: { driveId: string; id: string }): Promise<{ base: string; sheet: string }> => {
    const base = `/drives/${ref.driveId}/items/${ref.id}/workbook/worksheets`;
    const r = await graph.call<{ value?: { id: string; name: string }[] }>('GET', `${base}?$select=id,name`);
    const names = (r.value || []).map((w) => w.name);
    const sheet = sheetOf(cfg, 'student', names);
    if (!sheet) throw new Error(missingSheetText('roster', configSheet(cfg, 'student'), names));
    const w = (r.value || []).find((x) => x.name === sheet)!;
    return { base: `${base}/${encodeURIComponent(w.id)}`, sheet };
  };
  const readAt = async (ref: { driveId: string; id: string }): Promise<IClubRosterRead> => {
    const ws = await wsPath(ref);
    const u = await graph.call<{ address: string; values: Cell[][] }>('GET', `${ws.base}/usedRange(valuesOnly=true)?$select=address,values`);
    const st = rangeStart(u.address);
    const rows: Cell[][] = [];
    for (let r = 1; r < st.row; r++) rows.push([]);
    (u.values || []).forEach((r) => rows.push(new Array(st.col).fill('').concat(r)));
    const c = readClubColumn(rows);
    if (!c) throw new Error(`${FILE_LABEL.roster} '${ws.sheet}' 시트에서 '학번' 또는 '학년·반·번호'와 '이름' 머리글을 찾지 못했습니다. 머리글 이름을 확인해 주세요.`);
    const warnings: string[] = [];
    if (c.col < 0) warnings.push(`${FILE_LABEL.roster} '${ws.sheet}' 시트에 '동아리' 열이 없어 동아리를 비워 보입니다. 머리글에 '동아리' 열을 더해 주세요.`);
    return { members: clubMembersOf(c.list), warnings, rows: c.list, sheet: ws.sheet, col: c.col, driveId: ref.driveId, itemId: ref.id };
  };
  return {
    year,
    read: async () => readAt(await item()),
    write: async (base, members, opts) => {
      if (base.col < 0) throw new Error(`${FILE_LABEL.roster} '${base.sheet}' 시트에 '동아리' 열이 없어 저장하지 못했습니다. 머리글에 '동아리' 열을 더한 뒤 다시 해 주세요.`);
      const p = planClubCells(base.rows, members);
      if (p.missing.length && !(opts && opts.skipMissing)) {
        const ids = p.missing.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i);
        throw new Error(
          `${FILE_LABEL.roster} '${base.sheet}' 시트에서 찾지 못한 학생(학번 ${ids.slice(0, 5).join(', ')}${ids.length > 5 ? ` 외 ${ids.length - 5}명` : ''})이 있어 동아리를 저장하지 않았습니다. 학번과 이름을 확인하거나 학생 시트에 먼저 넣어 주세요.`
        );
      }
      if (!p.changes.length) return { changed: 0, missing: p.missing };
      const ref = { driveId: base.driveId, id: base.itemId };
      await inWorkbookSession(graph, ref.driveId, ref.id, async () => {
        // 읽은 뒤 그 줄·그 칸을 누가 고쳤으면 쓰지 않는다(다른 선생님이 같은 학생 동아리를 고친 경우 등)
        const fresh = await readAt(ref);
        const moved = fresh.col !== base.col || fresh.sheet !== base.sheet;
        const changedRow = p.changes.some((c) => {
          const n = fresh.rows.find((x) => x.row === c.row.row);
          return !n || n.id !== c.row.id || !sameName(n.name, c.row.name) || joinClubCell(splitClubCell(n.club)) !== joinClubCell(splitClubCell(c.row.club));
        });
        if (moved || changedRow) throw new Error(`그사이 다른 곳에서 ${FILE_LABEL.roster} '${base.sheet}' 시트를 고쳤습니다. 다시 읽은 뒤 해 주세요.`);
        const ws = await wsPath(ref);
        const sorted = p.changes.slice().sort((a, b) => a.row.row - b.row.row);
        // 이어진 줄은 한 번에 쓴다
        for (let i = 0; i < sorted.length; ) {
          let j = i;
          while (j + 1 < sorted.length && sorted[j + 1].row.row === sorted[j].row.row + 1) j++;
          const part = sorted.slice(i, j + 1);
          const a = `${colName(base.col)}${part[0].row.row}:${colName(base.col)}${part[part.length - 1].row.row}`;
          await graph.call('PATCH', `${ws.base}/range(address='${a}')`, { values: part.map((c) => [safeText(c.text)]) });
          i = j + 1;
        }
      });
      return { changed: p.changes.length, missing: p.missing };
    }
  };
}

/** 앱 데이터를 읽을 때 쓴 구성으로 동아리 자리를 만든다(구성이 없으면 기본 위치) */
export function clubRosterOf(graph: Graph, data: Pick<IAppData, 'rosterDriveId' | 'settings' | 'config'>, now: Date = new Date()): IClubRoster {
  return studentClubRoster(graph, data.config || DEFAULT_CONFIG, data, now);
}
