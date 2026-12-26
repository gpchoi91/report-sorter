import { Graph, inWorkbookSession, isStatus, withSheetUnprotected } from './graph';
import { DEFAULT_CONFIG, FILE_LABEL, IAppConfig, IAppData, configSheet, isLegacyHistory, missingSheetText, resolveConfiguredFile, sheetOf } from './config';
import { currentSchoolYear, toStudentId } from './classify';
import { colName, rangeStart } from './enrollment';
import { rosterSheetYearOf, rosterSwitchedTo, rosterYearMarks, rosterYearOf } from './myClass';
import { IAccountRow, accountRosterYear } from './midYear';
import { joinClubCell, splitClubCell } from './roster';
import type { IClubMember } from './clubEdit';
import { formalNameFromNote, sameStudentName } from './studentName';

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
  /** 비고의 '정식 이름: …'(있을 때만). 올린 동아리 편성의 이름이 이 이름이어도 같은 학생(9회차 R9F-6) */
  formalName?: string;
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

export interface IClubWrite {
  /** 바꾼 칸 수 */
  changed: number;
  /** 학번이 학생 시트에 아예 없는 학생(전입생 등, 아직 학생 줄이 없음) */
  missing: IClubMember[];
  /** 학번은 있는데 이름이 다른 학생(학번·이름 확인 필요) */
  mismatch: IClubMember[];
  /** 학생 시트에 이름이 다른 두 줄 이상으로 있는 학번 */
  dupIds: string[];
}

export interface IClubRoster {
  /** '학생' 시트가 담고 있는 학년도(3·4월 아직 새 명단을 올리기 전이면 지난 학년도) */
  year: number;
  read(): Promise<IClubRosterRead>;
  /**
   * members(학생마다 동아리 한 줄씩, 전체)대로 동아리 칸을 고친다. 바뀌는 칸만 쓴다.
   * base를 읽은 뒤 그 칸이나 그 줄 학생이 바뀌었으면 쓰지 않고 오류.
   * 시트에서 찾지 못한 학생(missing·mismatch)이 있으면 쓰지 않고 오류, skipMissing이면 그 학생만 빼고 쓴다
   */
  write(base: IClubRosterRead, members: IClubMember[], opts?: { skipMissing?: boolean }): Promise<IClubWrite>;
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
    const bi = at('비고');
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
      const formal = bi >= 0 ? formalNameFromNote(str(row[bi])) : undefined;
      list.push({ row: r + 1, id: toStudentId({ grade: g, cls: c, num: n }), name, club: col >= 0 ? str(row[col]) : '', ...(formal ? { formalName: formal } : {}) });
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

/**
 * 쓸 칸 계산(순수 함수): 학번과 이름이 같은 줄(같은 학생이 두 줄이면 두 줄 모두)에 쓴다.
 * missing: 학번이 시트에 없는 학생, mismatch: 학번은 있는데 이름이 다른 학생, dupIds: 이름이 다른 줄이 둘 이상인 학번
 */
export function planClubCells(
  list: IClubSheetRow[],
  members: IClubMember[]
): { changes: { row: IClubSheetRow; text: string }[]; missing: IClubMember[]; mismatch: IClubMember[]; dupIds: string[] } {
  const want = new Map<IClubSheetRow, string[]>();
  const missing: IClubMember[] = [];
  const mismatch: IClubMember[] = [];
  members.forEach((m) => {
    const byId = list.filter((s) => s.id === m.id);
    if (!byId.length) {
      missing.push(m);
      return;
    }
    // 학번이 같고 이름이 학생 시트 이름이나 비고의 정식 이름(띄어쓰기·영문 대소문자 무시)
    const at = byId.filter((s) => sameStudentName(s, m.name));
    if (!at.length) {
      mismatch.push(m);
      return;
    }
    at.forEach((row) => {
      const cur = want.get(row) || [];
      cur.push(m.club);
      want.set(row, cur);
    });
  });
  const changes: { row: IClubSheetRow; text: string }[] = [];
  list.forEach((s) => {
    const text = joinClubCell(want.get(s) || []);
    if (text !== joinClubCell(splitClubCell(s.club))) changes.push({ row: s, text });
  });
  const names: { [id: string]: string[] } = {};
  list.forEach((s) => {
    const l = (names[s.id] = names[s.id] || []);
    if (!l.some((n) => sameName(n, s.name))) l.push(s.name);
  });
  const dupIds = Object.keys(names).filter((id) => names[id].length > 1);
  return { changes, missing, mismatch, dupIds };
}

/** 학번 몇 개를 알림 글로(앞 5개 + 외 몇 명) */
export function idList(list: { id: string }[]): string {
  const ids = list.map((m) => m.id).filter((x, i, a) => a.indexOf(x) === i);
  return `${ids.slice(0, 5).join(', ')}${ids.length > 5 ? ` 외 ${ids.length - 5}명` : ''}`;
}

/** 동아리를 넣지 못한 학생 알림(학번만, 이름은 넣지 않음) */
export function clubSkipText(w: Pick<IClubWrite, 'missing' | 'mismatch' | 'dupIds'>): string[] {
  const out: string[] = [];
  if (w.mismatch.length) {
    const dup = w.dupIds.filter((id) => w.mismatch.some((m) => m.id === id));
    out.push(
      `학번은 학생 시트에 있는데 이름이 달라 동아리를 넣지 않은 학생이 있습니다(학번 ${idList(w.mismatch)}). 학번과 이름을 확인해 주세요.${
        dup.length ? ` 학번 ${dup.join(', ')}은(는) 학생 시트에 이름이 다른 두 줄 이상으로 있으니 먼저 정리해 주세요.` : ''
      }`
    );
  }
  return out;
}

/** 명단 학년도를 정하는 데 쓰는 자료(IAppData에서) */
export type IRosterYearData = Pick<IAppData, 'settings'> & { rosterYear?: number; students?: IAccountRow[]; loadedAt?: number };

/** 예전 파일을 바꾼 기록은 지금 통합 자료의 학년도가 아니므로 빼고 센다(검토 8회차 I13) */
const rosterHist = (data: Pick<IAppData, 'settings'>): NonNullable<NonNullable<IAppData['settings']['newYear']>['history']> => {
  const ny = data.settings && data.settings.newYear;
  return ny && Array.isArray(ny.history) ? ny.history.filter((h) => !isLegacyHistory(h)) : [];
};

/** rosterYearFor의 답(r)과 그것이 기댄 표시: 바꾸기 기록·수강 시트 학년도(marks)와 '학생' 시트 MS 계정(account). 모두 없으면 달로 짐작한 것(사진 2회차 Q4) */
export function rosterFactsFor(
  data: IRosterYearData,
  now: Date = new Date()
): { r: { year: number; stale?: number; guess?: boolean }; marks: { histLast?: number; fileYear?: number }; account?: number } {
  const hist = rosterHist(data);
  const cur = currentSchoolYear(now);
  const marks = rosterYearMarks(hist, data.rosterYear, cur);
  const base = rosterYearOf(hist, cur, now, data.rosterYear);
  const known = marks.histLast !== undefined || marks.fileYear !== undefined;
  const account = accountRosterYear(data.students, known ? rosterSheetYearOf(base) : undefined);
  return { r: account !== undefined ? rosterYearOf(hist, cur, now, data.rosterYear, account) : base, marks, ...(account !== undefined ? { account } : {}) };
}

/**
 * 앱 전체가 함께 쓰는 명단 학년도: 앱을 열 때 읽은 학생 명단(data.students)이 어느 학년도 것인지.
 * '학생' 시트 MS 계정(믿을 수 있을 때), 새 학년도 바꾸기 기록, 학생 통합 자료 '수강' 시트의 학년도(data.rosterYear)로 정한다.
 * 우리 반·봉사활동·과제·사진·비밀번호 권한·동아리 입력·내보내기·API가 모두 이것을 쓴다(학년도가 서로 갈리지 않게).
 * 반 기록을 읽고 쌓을 학년도는 rosterRecordYearOf(rosterYearFor(data)), 시트 학년도는 rosterSheetYearOf(rosterYearFor(data))
 */
export function rosterYearFor(data: IRosterYearData, now: Date = new Date()): { year: number; stale?: number; guess?: boolean } {
  return rosterFactsFor(data, now).r;
}

/**
 * 지금 학생 통합 자료 '파일'의 명단 학년도. 이 창을 연 뒤 앱에서 명단을 바꾸거나 되돌렸으면 기억한 학생·수강 학년도는
 * 바꾸기 전 것이라 빼고 바꾸기 기록으로 정한다(이 창에서 바꾸고 다시 되돌렸으면 기억한 것이 맞다). 그 밖에는 rosterYearFor와 같다. 파일을 고치는 관리 화면만 쓴다
 */
export function rosterFileYearFor(data: IRosterYearData, now: Date = new Date()): { year: number; stale?: number; guess?: boolean } {
  const at = data.loadedAt;
  const after = (t: string | undefined): boolean => at !== undefined && !!t && Date.parse(t) > at;
  const moved = rosterHist(data).some((h) => {
    const rb = (h.backups || []).filter((b) => b.kind === 'roster');
    const put = after(h.at) || rb.some((b) => after(b.afterAt));
    if (h.status === 'done') return (h.parts || []).indexOf('학생 명단') >= 0 && put !== (after(h.rolledBackAt) || rb.some((b) => after(b.rolledBackAt)));
    // 끊긴 바꾸기는 바꾼 것(parts)이 적혀 있지 않다: 반쯤 바뀐 파일을 읽은 창에서 되돌렸으면 기억한 것은 옛것
    return !put && rb.some((b) => after(b.rolledBackAt));
  });
  return rosterYearFor(moved ? { settings: data.settings } : data, now);
}

/** 앱에서 '학생 명단'을 그 학년도로 바꾼 기록이 있는가(학기 중 센스쿨 계정 판단, 검토 11회차 L6) */
export function rosterSwitchedFor(data: Pick<IAppData, 'settings'>, year: number): boolean {
  return rosterSwitchedTo(rosterHist(data), year);
}

const safeText = (v: string): string => (/^[=+\-@]/.test(v) ? `'${v}` : v);

/**
 * 학생 통합 자료 '학생' 시트를 동아리 자리로 쓰는 것. year는 그 시트가 담은 학년도(rosterFileYearFor, 지금 파일).
 */
export function studentClubRoster(
  graph: Graph,
  cfg: IAppConfig,
  data: Pick<IAppData, 'rosterDriveId'> & IRosterYearData,
  now: Date = new Date()
): IClubRoster {
  const year = rosterSheetYearOf(rosterFileYearFor(data, now));
  const item = async (): Promise<{ driveId: string; id: string }> => {
    const it = await resolveConfiguredFile(graph, cfg, data, 'roster');
    return { driveId: it.driveId, id: it.id };
  };
  const wsPath = async (ref: { driveId: string; id: string }): Promise<{ base: string; sheet: string }> => {
    const base = `/drives/${ref.driveId}/items/${ref.id}/workbook/worksheets`;
    const r = await graph.call<{ value?: { id?: string; name: string }[] }>('GET', `${base}?$select=id,name`);
    const names = (r.value || []).map((w) => w.name);
    const sheet = sheetOf(cfg, 'student', names);
    if (!sheet) throw new Error(missingSheetText('roster', configSheet(cfg, 'student'), names));
    const w = (r.value || []).find((x) => x.name === sheet)!;
    // id가 없으면(일부 응답·미리 보기) 시트 이름으로 부른다(새 학년도 바꾸기와 같게)
    return { base: `${base}/${encodeURIComponent(w.id || sheet.replace(/'/g, "''"))}`, sheet };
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
      const out = { missing: p.missing, mismatch: p.mismatch, dupIds: p.dupIds };
      if ((p.missing.length || p.mismatch.length) && !(opts && opts.skipMissing)) {
        const all = p.missing.concat(p.mismatch);
        const dup = p.dupIds.filter((id) => all.some((m) => m.id === id));
        throw new Error(
          `${FILE_LABEL.roster} '${base.sheet}' 시트에서 찾지 못한 학생(학번 ${idList(all)})이 있어 동아리를 저장하지 않았습니다. 학번과 이름을 확인하거나 학생 시트에 먼저 넣어 주세요.${
            dup.length ? ` 학번 ${dup.join(', ')}은(는) 학생 시트에 이름이 다른 두 줄 이상으로 있습니다.` : ''
          }`
        );
      }
      if (!p.changes.length) return { changed: 0, ...out };
      const ref = { driveId: base.driveId, id: base.itemId };
      try {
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
          // 줄 번호별 글자를 이어진 줄은 한 번에 쓴다
          const put = async (cells: { row: number; text: string }[]): Promise<void> => {
            for (let i = 0; i < cells.length; ) {
              let j = i;
              while (j + 1 < cells.length && cells[j + 1].row === cells[j].row + 1) j++;
              const part = cells.slice(i, j + 1);
              const a = `${colName(base.col)}${part[0].row}:${colName(base.col)}${part[part.length - 1].row}`;
              await graph.call('PATCH', `${ws.base}/range(address='${a}')`, { values: part.map((c) => [safeText(c.text)]) });
              i = j + 1;
            }
          };
          let shifted = false;
          // 암호 없는 시트 보호는 잠깐 풀고 쓴 뒤 다시 건다(새 학년도 바꾸기와 같은 방법)
          await withSheetUnprotected(graph, ws.base, ws.sheet, async () => {
            await put(sorted.map((c) => ({ row: c.row.row, text: c.text })));
            // 확인과 쓰기 사이에 줄이 끼어들거나 빠졌으면(실행기·엑셀 온라인) 옆 학생 칸에 썼을 수 있다: 쓴 줄의 학번·이름을 다시 본다
            const after = await readAt(ref);
            const wrong = sorted.filter((c) => {
              const n = after.rows.find((x) => x.row === c.row.row);
              return !n || n.id !== c.row.id || !sameName(n.name, c.row.name);
            });
            if (!wrong.length) return;
            shifted = true;
            // 쓴 칸을 쓰기 전 값으로 되돌린다: 제자리면 읽은 값, 다른 학생이 온 줄이면 그 학생의 확인 때 값(모르면 빈 칸)
            const back = sorted.map((c) => {
              if (wrong.indexOf(c) < 0) return { row: c.row.row, text: c.row.club };
              const n = after.rows.find((x) => x.row === c.row.row);
              const was = n ? fresh.rows.find((x) => x.id === n.id && sameName(x.name, n.name)) : undefined;
              return { row: c.row.row, text: was ? was.club : '' };
            });
            await put(back);
          });
          if (shifted) throw new Error(`그사이 다른 곳에서 ${FILE_LABEL.roster} '${base.sheet}' 시트에 줄을 넣거나 뺐습니다. 쓴 칸은 되돌렸으니 다시 읽은 뒤 해 주세요.`);
        });
      } catch (e) {
        if ((isStatus(e, 403) || isStatus(e, 401)) && (e as { code?: string }).code !== 'testGuard')
          throw new Error(`${FILE_LABEL.roster} 파일을 고칠 권한이 없어 동아리를 저장하지 못했습니다. 이 일을 하려면 '${FILE_LABEL.roster}' 파일 편집 권한이 있어야 합니다(관리자에게 부탁해 주세요).`);
        throw e;
      }
      return { changed: p.changes.length, ...out };
    }
  };
}

/** 앱 데이터를 읽을 때 쓴 구성으로 동아리 자리를 만든다(구성이 없으면 기본 위치) */
export function clubRosterOf(graph: Graph, data: Pick<IAppData, 'rosterDriveId' | 'config'> & IRosterYearData, now: Date = new Date()): IClubRoster {
  return studentClubRoster(graph, data.config || DEFAULT_CONFIG, data, now);
}
