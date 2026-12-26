import { loadWorkbook, sheetToRows } from './excelSplit';
import { CLUB_LIST_SHEET, CLUB_MEMBER_SHEET, CLUB_SHEET, DETAIL_SHEET, IClubInfo, IClubRow, IStudentDetail, clubKey, parseClubList, parseClubs, parseStudentDetails } from './myClass';
import { SEN_CLEAR, SEN_PASSWORD_HEAD, colOf, detectKind, hasSenColumn, senColumnHeader, senSheetHeader, senValueOk, targetHeader } from './newYear';
import { splitClubCell } from './roster';
import { friendlyError } from './graph';
import { formalNameFromNote, sameStudentName } from './studentName';
import { IStudent, IStudentRef, toStudentId } from './classify';

/**
 * ⚙️ 관리 › 새 학년도·학생 자료 › 학기 중 다시 올리기(1.77.0).
 * 사용자(2026-12-11): 전입생 한두 명의 생년월일·수강(블록)·동아리를 관리자가 올린다. 'N명 빠짐'처럼 다른 학생이 빠지면 안 된다.
 * → 올린 파일에 있는 학생만 더하거나 고치고, 파일에 없는 학생은 손대지 않는다(합치기). 여기 함수는 화면·저장과 떨어진 계산만 한다.
 */

/** 학기 중 다시 올리기 양식의 수강 시트 이름 */
export const ENROLL_SHEET = '수강';
/** 학기 중 다시 올리기 양식의 센스쿨 계정 시트 이름(newYearTemplate.MID_SHEETS.sen과 같음) */
export const SEN_SHEET = '센스쿨 계정';
/** 양식 안 설명 시트(자료로 읽지 않음). newYearTemplate.HELP_SHEET와 같음 */
const HELP = '작성 방법';

/** 명단 학년도(rosterYearFor): stale이 짐작(guess)뿐인지 함께 */
export interface IMidRosterYear {
  year: number;
  stale?: number;
  guess?: boolean;
  /** 앱에서 '학생 명단'을 year 학년도로 바꾼 기록이 있음(rosterSwitchedFor, 검토 11회차 L6) */
  switched?: boolean;
}

const yearMismatch = (what: string, ry: IMidRosterYear): string =>
  `${what}은 지금 학생 통합 자료(${ry.year}학년도)에 들어가므로 ${ry.year}학년도를 골랐을 때만 올릴 수 있습니다.`;

/**
 * 학기 중 다시 올리기의 수강을 막아야 하는 까닭(없으면 undefined, 검토 8회차 I1).
 * 수강은 '수강' 시트 안에서 학년·반·번호·성명으로 맞추므로 '학생' 시트 학년도만으로는 막지 않는다.
 * 고른 학년도가 명단 학년도와 다르거나, 올린 수강 시트의 학년도 칸이 고른 학년도와 다를 때 막는다.
 * 검토 10회차 K2: 지금 '수강' 시트(sheetYear)의 학년도를 알고 그것이 고른 학년도보다 앞이면 stale이든 아니든 막는다
 * (새 학년도 바꾸기에서 학생 명단만 바꾸고 수강은 지난 학년도로 남은 경우, 새 학년도 수강을 섞게 되므로).
 * '새 학년도 한 번에 바꾸기'는 수강만 올려도 바꿀 수 있으므로 그리로 안내한다.
 * 검토 9회차 J1·10회차 K6: stale이 확실하고(짐작 아님) 올린 수강 시트의 학년도 칸이 그 지난 학년도이면 따로 알린다. 짐작뿐인 stale은 통과.
 */
export function midEnrollBlock(year: number, ry: IMidRosterYear, uploadYears: number[] = [], sheetYear?: number): string | undefined {
  if (year !== ry.year) return yearMismatch('수강', ry);
  if (sheetYear !== undefined && sheetYear < year)
    return `학생 통합 자료의 '수강' 시트가 아직 ${sheetYear}학년도라 ${year}학년도 학생 수강을 섞어 넣지 않습니다. ${
      ry.stale !== undefined && !ry.guess
        ? `'🗓️ 새 학년도 한 번에 바꾸기'에서 ${year}학년도 명단과 전체 학생 수강(나이스 학생편성현황 전체)으로 먼저 바꿔 주세요.`
        : `'🗓️ 새 학년도 한 번에 바꾸기'에서 ${year}학년도 전체 학생 수강(나이스 학생편성현황 전체)만 올려 먼저 바꿔 주세요. 올린 시트만 바뀌고 학생 명단은 그대로입니다. 몇 명 것만 올리면 '수강' 시트가 그 학생들로만 바뀝니다.`
    }`;
  if (ry.stale !== undefined && !ry.guess && uploadYears.indexOf(ry.stale) >= 0)
    return `올린 수강 시트의 학년도 칸이 ${ry.stale}학년도이고 학생 통합 자료도 아직 ${ry.stale}학년도라 ${year}학년도 수강에 넣지 않습니다. '🗓️ 새 학년도 한 번에 바꾸기'에서 ${year}학년도 명단으로 먼저 바꾼 뒤, 학년도 칸이 ${year}이거나 빈 수강 시트를 올려 주세요.`;
  const other = uploadYears.filter((y, i, a) => y !== year && a.indexOf(y) === i);
  if (other.length)
    return `올린 수강 시트의 학년도 칸이 ${other.join('·')}학년도라 ${year}학년도 수강에 넣지 않습니다. 학년도 칸을 ${year}로 고치거나 비워서 다시 올려 주세요.`;
  return undefined;
}

/** 올린 수강 시트의 학년도 칸 값(2000~2999만, 칸이 없거나 비면 빈 목록) */
export function uploadEnrollYears(rows: string[][]): number[] {
  try {
    const up = enrollStudents(rows);
    if (up.cols.year < 0) return [];
    const out: number[] = [];
    up.students.forEach((s) =>
      s.rows.forEach((r) => {
        const m = /\d+/.exec(String(r[up.cols.year] || ''));
        const y = m ? Number(m[0]) : NaN;
        if (y >= 2000 && y <= 2999 && out.indexOf(y) < 0) out.push(y);
      })
    );
    return out;
  } catch {
    return [];
  }
}

/**
 * '학생' 시트 MS 계정으로 본 시트 학년도(검토 8회차 I1). MS 계정은 '학년도 뒤 두 자리_학번@…'이라
 * 계정 칸 앞 두 자리가 절반 넘게 같으면 그 학년도로 본다. 그런 계정이 없거나 갈리면 undefined
 */
export function msAccountYear(rows: string[][]): number | undefined {
  const cnt: { [yy: string]: number } = {};
  let total = 0;
  rows.forEach((r) =>
    (r || []).forEach((v) => {
      const m = /^(\d{2})_\d{4,6}@/.exec(String(v || '').trim());
      if (!m) return;
      total++;
      cnt[m[1]] = (cnt[m[1]] || 0) + 1;
    })
  );
  const best = Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0];
  return best !== undefined && cnt[best] * 2 > total ? 2000 + Number(best) : undefined;
}

/** 학생 시트 한 줄의 MS 계정과 학번 */
export type IAccountRow = { email?: string } & Partial<IStudentRef>;

/**
 * MS 계정 앞자리를 믿어도 되는가(사진 3회차 R2): 계정이 있는 줄 가운데 절반 넘게 계정 속 학번('yy_학번@')이 그 줄 학번과 같을 때만.
 * 명단은 새 학년도로 바꿨는데 계정은 지난해 그대로인 시트(계정 속 학번이 지난해 학번)는 앞자리가 명단 학년도를 말하지 않는다.
 * 사진 6회차 U1: 맞는 줄은 가장 많은 앞자리(ms, 주지 않으면 msAccountYear로 구함)의 줄만 센다.
 * 다른 앞자리 줄이 맞아도 그 앞자리 학년도를 말해 주지 않는다
 */
export function msAccountMatchesRows(rows: IAccountRow[] | undefined, ms?: number): boolean {
  const list = rows || [];
  const year = ms !== undefined ? ms : msAccountYear(list.map((s) => [String((s && s.email) || '')]));
  if (year === undefined) return false;
  const yy = String(year % 100).padStart(2, '0');
  let has = 0;
  let same = 0;
  list.forEach((s) => {
    const e = String((s && s.email) || '').trim();
    if (!/^\d{2}_\d{4,6}@/.test(e)) return;
    has++;
    const m = /^(\d{2})_(\d{5})@/.exec(e);
    if (!m || m[1] !== yy) return;
    const g = Number(s.grade);
    const c = Number(s.cls);
    const n = Number(s.num);
    if ([g, c, n].every((v) => Number.isInteger(v) && v > 0) && m[2] === toStudentId({ grade: g, cls: c, num: n })) same++;
  });
  return same * 2 > has;
}

/**
 * '학생' 시트 MS 계정으로 확실히 아는 명단 학년도(앞자리를 믿을 수 없으면 undefined).
 * marked: 바꾸기 기록·수강 시트 학년도 칸이 말하는 학년도. 그것과 다르게 말하려면 계정이 있는 줄만이 아니라
 * 명단 전체의 절반 넘는 줄이 그래야 한다(계정을 아직 몇 명만 적은 명단에서 우연히 맞은 한두 줄로 기록을 뒤집지 않게)
 */
export function accountRosterYear(rows: IAccountRow[] | undefined, marked?: number): number | undefined {
  const list = rows || [];
  const ms = msAccountYear(list.map((s) => [String((s && s.email) || '')]));
  if (ms === undefined || !msAccountMatchesRows(list, ms)) return undefined;
  if (marked === undefined || marked === ms) return ms;
  const yy = `${String(ms % 100).length < 2 ? '0' : ''}${ms % 100}_`;
  return list.filter((s) => String((s && s.email) || '').trim().indexOf(yy) === 0).length * 2 > list.length ? ms : undefined;
}

/**
 * 학기 중 다시 올리기의 센스쿨 계정을 막을지·확인받을지(검토 8회차 I1). 센스쿨 계정은 '학생' 시트를 학번으로 찾으므로
 * 시트가 지난 학년도 명단이면 엉뚱한 학생 칸에 들어간다. 다만 확실할 때만 막는다.
 * - 고른 학년도가 명단 학년도와 다르면 막음
 * - 시트 MS 계정 앞자리(msYear)가 명단 학년도 이상이면 지금 학년도 명단으로 보고 막지 않음
 * - stale이 기록·파일 학년도로 정해졌거나(guess 아님) MS 계정 앞자리가 지난 학년도이면 막음
 * - 3~4월에 기록도 수강 학년도도 없어 짐작만 한 stale이면 막지 않고 확인(warn)을 받음
 * - 검토 11회차 L6: MS 계정 앞자리가 명단 학년도보다 앞이면 stale이 없어도 막음(수강만 새 학년도로 바꾸고 학생 명단은 그대로인 5월 등).
 *   다만 앱에서 '학생 명단'을 그 학년도로 바꾼 기록(switched)이 있으면 계정 주소만 아직 안 바꾼 것으로 보고 막지 않음
 */
export function midSenCheck(year: number, ry: IMidRosterYear, msYear?: number): { block?: string; warn?: string } {
  if (year !== ry.year) return { block: yearMismatch('센스쿨 계정', ry) };
  const oldSheet = (sheetYear: number): { block: string } => ({
    block: `학생 통합 자료 '학생' 시트가 아직 ${sheetYear}학년도 명단이라 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 새 학년도 학생 명단을 먼저 바꿔 주세요('🗓️ 새 학년도 한 번에 바꾸기').`
  });
  if (msYear !== undefined)
    return msYear >= ry.year || ry.switched
      ? {}
      : {
          block: `학생 통합 자료 '학생' 시트의 MS 계정 앞자리가 아직 ${msYear}학년도라 지난 학년도 명단으로 보고 센스쿨 계정을 올리지 않습니다(지난해 학번으로는 엉뚱한 학생에게 들어갈 수 있음). 학생 계정 학년 전환을 마친 뒤 '🗓️ 새 학년도 한 번에 바꾸기'에서 새 MS 계정이 들어간 새 학년도 학생 명단으로 한 번 바꿔 주세요. 명단을 손으로 바꿨을 때도 같습니다.`
        };
  if (ry.stale === undefined) return {};
  if (ry.guess)
    return {
      warn: `지금이 학년 초인데 학생 통합 자료 '학생' 시트가 ${ry.year}학년도 명단인지 앱이 알 수 없습니다(바꾸기 기록과 수강 학년도가 없음). ${ry.year}학년도 학생 명단으로 바꾼 뒤라면 확인란을 고르고 저장해 주세요. 아직 ${ry.stale}학년도 명단이면 지난해 학번으로 엉뚱한 학생 칸에 들어갈 수 있습니다.`
    };
  return oldSheet(ry.stale);
}

const sq = (s: string | undefined): string => (s || '').replace(/\s/g, '');
const key = (h: string): string => String(h || '').replace(/[\s_·.()]/g, '').toLowerCase();
const numOf = (v: string | undefined): number => {
  const m = /\d+/.exec(String(v || ''));
  return m ? Number(m[0]) : NaN;
};

// ---------------------------------------------------------------- 올린 파일 읽기

export interface IMidUpload {
  details: IStudentDetail[];
  clubs: IClubRow[];
  /** 동아리 목록 시트(2.3.0): 적은 동아리만 더하거나 고침 */
  clubList: IClubInfo[];
  /** 학번·센스쿨 계정 시트(3월에 받은 SEN스쿨 아이디): 학생 시트 센스쿨 계정 칸만 채움 */
  sen: ISenRow[];
  /** 수강(학생편성현황 모양) 시트: 머리글 줄 포함 그대로 */
  enroll?: { rows: string[][]; from: string };
  /** 읽은 시트 설명(화면 표시) */
  used: string[];
  warnings: string[];
}

/**
 * 여러 파일·시트에서 학생 정보·수강·동아리를 찾는다. 시트 이름('학생'·'수강'·'동아리')이 맞으면 그 종류로,
 * 아니면 머리글로 알아본다(나이스 학생편성현황을 그대로 올려도 됨). 머리글만 있는 빈 시트는 건너뛴다.
 */
export async function readMidUpload(files: { name: string; buf: ArrayBuffer }[]): Promise<IMidUpload> {
  const sheets: { file: string; sheet: string; rows: string[][] }[] = [];
  for (const f of files) {
    const wb = await loadWorkbook(f.name, f.buf);
    wb.worksheets.forEach((ws) => {
      if (ws.name.trim() === HELP) return;
      sheets.push({ file: f.name, sheet: ws.name, rows: sheetToRows(ws) });
    });
  }
  return midUploadFromSheets(sheets);
}

/** 학생 시트의 동아리 칸(학번·학년·반·번호·이름·동아리): 칸이 찬 학생만, 여러 동아리는 한 줄씩 */
export function studentSheetClubs(rows: string[][]): IClubRow[] {
  let h = -1;
  for (let r = 0; r < Math.min(rows.length, 30) && h < 0; r++) {
    const t = (rows[r] || []).map(key);
    if (t.indexOf('동아리') >= 0 && (t.indexOf('이름') >= 0 || t.indexOf('성명') >= 0) && (t.indexOf('학번') >= 0 || (t.indexOf('학년') >= 0 && t.indexOf('반') >= 0 && t.indexOf('번호') >= 0))) h = r;
  }
  if (h < 0) return [];
  const H = rows[h].map(key);
  const at = (row: string[], ...names: string[]): string => {
    for (const n of names) {
      const i = H.indexOf(n);
      if (i >= 0) return String(row[i] || '').trim();
    }
    return '';
  };
  const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
  const out: IClubRow[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    let id = at(row, '학번').replace(/\s/g, '');
    const g = numOf(at(row, '학년'));
    const c = numOf(at(row, '반'));
    const n = numOf(at(row, '번호'));
    if (!/^\d{5}$/.test(id) && !isNaN(g) && !isNaN(c) && !isNaN(n)) id = `${g}${pad(c)}${pad(n)}`;
    const name = at(row, '이름', '성명');
    if (!/^\d{5}$/.test(id) || !name) continue;
    splitClubCell(at(row, '동아리', '동아리명')).forEach((club) => out.push({ id, name, club, teachers: [] }));
  }
  return out;
}

export function midUploadFromSheets(sheets: { file: string; sheet: string; rows: string[][] }[]): IMidUpload {
  const out: IMidUpload = { details: [], clubs: [], clubList: [], sen: [], used: [], warnings: [] };
  const enrollParts: { rows: string[][]; from: string }[] = [];
  const other: string[] = [];
  for (const s of sheets) {
    const where = `${s.file} › ${s.sheet}`;
    const name = s.sheet.trim();
    const hasRows = s.rows.filter((r) => r.some((v) => String(v || '').trim())).length > 1;
    /** 이 시트의 센스쿨 계정 열을 읽어 out.sen에 더한다(학번 열이 없으면 읽지 않았다고 알림) */
    const takeSen = (header?: number): void => {
      const h = header === undefined ? senColumnHeader(s.rows) : header;
      if (h < 0) {
        out.warnings.push(`${where}: 센스쿨 계정 열은 학번 열이 없어 읽지 않았습니다. 학번 열을 더하거나 학번·센스쿨 계정 두 칸만 있는 '${SEN_SHEET}' 시트에 적어 주세요.`);
        return;
      }
      const r = readSenRows(s.rows, h);
      out.warnings.push(...r.warnings.map((w) => `${where}: ${w}`));
      if (r.list.length) {
        out.sen.push(...r.list);
        out.used.push(`${where}: 센스쿨 계정 ${r.list.length}명`);
      }
    };
    // '학생' 시트는 늘 학생 정보로 읽는다(센스쿨 계정 열이 있으면 그 열도 읽음, 검토 5회차 F2).
    // 다른 이름의 학번·센스쿨 계정 시트는 학생 정보보다 먼저 본다(학번·이름·센스쿨 계정만 있어도 학생 정보로 읽지 않게)
    if (name !== DETAIL_SHEET && (name === SEN_SHEET || senSheetHeader(s.rows) >= 0)) {
      if (!hasRows) continue;
      takeSen(name === SEN_SHEET ? senColumnHeader(s.rows) : senSheetHeader(s.rows));
      continue;
    }
    const auto = detectKind(s.rows);
    const kind: 'detail' | 'club' | 'clubList' | 'enroll' | undefined =
      auto === 'enroll' || name === ENROLL_SHEET
        ? 'enroll'
        : name === CLUB_LIST_SHEET || auto === 'clubList'
          ? 'clubList'
          : name === CLUB_MEMBER_SHEET || name === CLUB_SHEET || auto === 'club'
            ? 'club'
            : name === DETAIL_SHEET || auto === 'student'
              ? 'detail'
              : undefined;
    const hasData = hasRows;
    const senCol = hasData && hasSenColumn(s.rows);
    if (!kind) {
      if (hasData && (auto === 'course' || auto === 'homeroom')) other.push(where);
      else if (senCol) takeSen();
      continue;
    }
    if (!hasData) continue;
    // 학생 정보 시트가 아닌데 센스쿨 계정 열이 있으면 읽지 않았다고 알린다(말없이 버리지 않게)
    if (senCol && kind !== 'detail')
      out.warnings.push(`${where}: 이 시트의 센스쿨 계정 열은 읽지 않았습니다. 학번·센스쿨 계정 두 칸만 있는 '${SEN_SHEET}' 시트나 '${DETAIL_SHEET}' 시트에 적어 주세요.`);
    try {
      if (kind === 'detail') {
        // 센스쿨 계정 열은 학생 정보와 따로 학생 통합 자료 '학생' 시트 칸으로 간다(학생 정보 줄이 없어도 읽음)
        if (senCol) takeSen();
        const r = parseStudentDetails(s.rows);
        if (!r.list.length) continue;
        out.details.push(...r.list);
        out.warnings.push(...r.warnings);
        out.used.push(`${where}: 학생 정보 ${r.list.length}명`);
        // 학생 통합 자료 '학생' 시트를 그대로 올렸으면 동아리 칸이 찬 학생의 동아리도 함께(빈 칸은 '아직 안 정함'이라 건너뜀)
        const cl = studentSheetClubs(s.rows);
        if (cl.length) {
          out.clubs.push(...cl);
          out.used.push(`${where}: 동아리 칸 ${cl.length}줄`);
        }
      } else if (kind === 'club') {
        const r = parseClubs(s.rows);
        if (!r.list.length) continue;
        out.clubs.push(...r.list);
        out.warnings.push(...r.warnings);
        out.used.push(`${where}: 학생 동아리 ${r.list.length}줄`);
      } else if (kind === 'clubList') {
        const r = parseClubList(s.rows);
        if (!r.list.length) continue;
        out.clubList.push(...r.list);
        out.warnings.push(...r.warnings.filter((w) => w.indexOf('담당 교사가 비어') < 0));
        out.used.push(`${where}: 동아리 목록 ${r.list.length}개`);
      } else {
        if (targetHeader(s.rows, 'enroll') < 0) {
          out.warnings.push(`${where}: 수강 시트에서 '반·번호·성명·개설강의실' 머리글을 찾지 못해 건너뛰었습니다.`);
          continue;
        }
        enrollParts.push({ rows: s.rows, from: where });
      }
    } catch (e) {
      out.warnings.push(`${where}: ${friendlyError(e)}`);
    }
  }
  if (other.length) out.warnings.push(`${other.join(', ')}: 반·담임·담당 수업은 이 화면에서 바꾸지 않습니다. 아래 '수업·시간표·명단 바꾸러 가기'에서 바꿔 주세요.`);
  if (enrollParts.length > 1) out.warnings.push(`수강 시트가 ${enrollParts.length}개라 첫 번째(${enrollParts[0].from})만 씁니다. 한 시트에 모아 주세요.`);
  if (enrollParts.length) {
    const n = enrollStudents(enrollParts[0].rows).students.length;
    if (n) {
      out.enroll = enrollParts[0];
      out.used.push(`${enrollParts[0].from}: 수강 ${n}명`);
    } else out.warnings.push(`${enrollParts[0].from}: 학년·반·번호·성명을 모두 읽은 수강 줄이 없습니다(학년 열이 있는지 확인).`);
  }
  // 같은 학생이 두 번 나오면 뒤 줄을 쓴다
  const dupS = dedupe(out.sen, (s) => s.id);
  out.sen = dupS.list;
  if (dupS.dups.length) out.warnings.push(`센스쿨 계정에 같은 학번이 두 번 이상 나와 아래 줄을 썼습니다: ${dupS.dups.join(', ')}.`);
  const dupD = dedupe(out.details, (s) => s.id);
  out.details = dupD.list;
  if (dupD.dups.length) out.warnings.push(`학생 정보에 같은 학번이 두 번 이상 나와 아래 줄을 썼습니다: ${dupD.dups.join(', ')}.`);
  return out;
}

// ---------------------------------------------------------------- 센스쿨 계정(학번·센스쿨 계정 두 칸)


export interface ISenRow {
  id: string;
  /** 이름 칸이 있으면 학생 시트 이름과 맞는지 본다 */
  name?: string;
  /** 새 값(clear면 빈 글자) */
  value: string;
  clear: boolean;
  row: number;
}

/**
 * 학번·센스쿨 계정 시트 읽기. 비운 칸은 '그대로 둠'이라 넣지 않고, '지움'은 지우기로 읽는다.
 * 비밀번호 같은 열이 있어도 읽지 않는다(앱은 아이디만 둔다).
 */
export function readSenRows(rows: string[][], header?: number): { list: ISenRow[]; warnings: string[] } {
  const h = header === undefined ? senSheetHeader(rows) : header;
  const warnings: string[] = [];
  if (h < 0) return { list: [], warnings: ["'학번'과 '센스쿨 계정' 머리글을 찾지 못해 건너뛰었습니다."] };
  const H = rows[h];
  const c = { id: colOf(H, 'id'), sen: colOf(H, 'sen'), name: colOf(H, 'name') };
  if (H.some((x) => SEN_PASSWORD_HEAD.test(String(x || '').replace(/\s/g, ''))))
    warnings.push('비밀번호 열은 읽지 않았습니다. 파일에서 그 열을 지우고, 비밀번호는 어디에도 적지 않습니다.');
  const list: ISenRow[] = [];
  const bad: number[] = [];
  const odd: string[] = [];
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const at = (i: number): string => (i >= 0 ? String(row[i] === undefined || row[i] === null ? '' : row[i]).trim() : '');
    const id = at(c.id).replace(/\s/g, '');
    const v = at(c.sen);
    if (!id && !v) continue;
    if (!/^\d{5}$/.test(id)) {
      bad.push(r + 1);
      continue;
    }
    if (!v) continue;
    const clear = SEN_CLEAR.indexOf(v) >= 0;
    // 아이디만 받는다: 띄어쓰기·/·:가 있거나 비밀번호를 함께 적은 것 같으면 넣지 않는다(값은 알림에 적지 않음, 검토 5회차 F6)
    if (!clear && !senValueOk(v)) {
      odd.push(`${id}(엑셀 ${r + 1}줄)`);
      continue;
    }
    const name = at(c.name);
    list.push({ id, ...(name ? { name } : {}), value: clear ? '' : v, clear, row: r + 1 });
  }
  if (bad.length) warnings.push(`학번이 5자리 숫자가 아닌 줄 ${bad.length}개는 건너뛰었습니다(엑셀 ${bad.slice(0, 5).join(', ')}줄${bad.length > 5 ? ' 외' : ''}).`);
  if (odd.length)
    warnings.push(
      `센스쿨 계정 칸에 띄어쓰기나 / : 같은 글자가 있어 넣지 않은 학번 ${odd.length}개: ${odd.slice(0, 10).join(', ')}${odd.length > 10 ? ' 외' : ''}. 아이디만 적고 비밀번호는 적지 않습니다.`
    );
  return { list, warnings };
}

/** 센스쿨 계정 값 검사는 새 학년도 읽기와 같은 함수(newYear.ts, 검토 6회차 G3) */
export { senValueOk };

export type SenKind = 'change' | 'fill' | 'clear';
export const SEN_KIND_TEXT: Record<SenKind, string> = { change: '고침', fill: '새로 넣음', clear: '지움' };

export interface ISenChange {
  id: string;
  name: string;
  /** 학생 시트 엑셀 줄 번호(1부터) */
  row: number;
  before: string;
  after: string;
  kind: SenKind;
}

export interface ISenPlan {
  /** 학생 시트 머리글 줄(0부터, 없으면 -1) */
  header: number;
  /** 센스쿨 계정 열(0부터, 없으면 -1) */
  col: number;
  changes: ISenChange[];
  counts: Record<SenKind, number>;
  /** 값이 같아 그대로인 학생 수 */
  same: number;
  /** 넣지 못한 줄(학번 없음·이름 다름·같은 학번 두 줄) */
  skipped: { id: string; why: string }[];
}

/**
 * 지금 학생 시트(줄 그대로)에 올린 센스쿨 계정을 맞춰 바뀔 칸을 계산한다. 학번이 한 줄만 있고, 이름 칸을 적었으면 이름도 같은 학생만.
 * 올린 파일에 없는 학생과 비운 칸은 그대로 둔다.
 */
export function planSenColumn(rows: string[][], upload: ISenRow[]): ISenPlan {
  const out: ISenPlan = { header: -1, col: -1, changes: [], counts: { change: 0, fill: 0, clear: 0 }, same: 0, skipped: [] };
  const h = targetHeader(rows, 'student');
  if (h < 0) return out;
  out.header = h;
  const H = rows[h];
  out.col = colOf(H, 'sen');
  if (out.col < 0) return out;
  // 비고 칸의 '정식 이름: …'도 같은 학생 이름으로 본다(8회차 A)
  const note = H.findIndex((x) => String(x || '').replace(/\s/g, '') === '비고');
  const c = { id: colOf(H, 'id'), grade: colOf(H, 'grade'), cls: colOf(H, 'cls'), num: colOf(H, 'num'), name: colOf(H, 'name') };
  const pad = (n: number): string => (n < 10 ? `0${n}` : String(n));
  const at: { [id: string]: { row: number; name: string; formalName?: string; sen: string }[] } = {};
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const v = (i: number): string => (i >= 0 ? String(row[i] === undefined || row[i] === null ? '' : row[i]).trim() : '');
    let id = v(c.id).replace(/\s/g, '');
    if (!/^\d{5}$/.test(id)) {
      const g = numOf(v(c.grade));
      const k = numOf(v(c.cls));
      const n = numOf(v(c.num));
      id = !isNaN(g) && !isNaN(k) && !isNaN(n) ? `${g}${pad(k)}${pad(n)}` : '';
    }
    if (!id) continue;
    (at[id] = at[id] || []).push({ row: r + 1, name: v(c.name), formalName: formalNameFromNote(v(note)), sen: v(out.col) });
  }
  upload.forEach((u) => {
    const hit = at[u.id] || [];
    if (!hit.length) return out.skipped.push({ id: u.id, why: '학생 시트에 없음' });
    if (hit.length > 1) return out.skipped.push({ id: u.id, why: '학생 시트에 같은 학번이 두 줄 이상' });
    const s = hit[0];
    if (u.name && !sameStudentName(s, u.name)) return out.skipped.push({ id: u.id, why: '이름이 다름' });
    const after = u.clear ? '' : u.value;
    if (after === s.sen) {
      out.same++;
      return;
    }
    const kind: SenKind = !after ? 'clear' : s.sen ? 'change' : 'fill';
    out.counts[kind]++;
    out.changes.push({ id: u.id, name: s.name, row: s.row, before: s.sen, after, kind });
  });
  return out;
}

/** 미리 보기·확인 창에 쓸 개수 글(예: 바뀜 2명, 새로 채움 30명) */
export function senCountText(p: Pick<ISenPlan, 'counts'>): string {
  return (['change', 'fill', 'clear'] as SenKind[])
    .filter((k) => p.counts[k])
    .map((k) => `${SEN_KIND_TEXT[k]} ${p.counts[k]}명`)
    .join(', ');
}

function dedupe<T>(list: T[], k: (x: T) => string): { list: T[]; dups: string[] } {
  const at: { [k: string]: number } = {};
  const out: T[] = [];
  const dups: string[] = [];
  list.forEach((x) => {
    const id = k(x);
    if (at[id] !== undefined) {
      out[at[id]] = x;
      if (dups.indexOf(id) < 0) dups.push(id);
    } else {
      at[id] = out.length;
      out.push(x);
    }
  });
  return { list: out, dups };
}

// ---------------------------------------------------------------- 학생 정보 합치기

export type MidKind = 'add' | 'update' | 'same' | 'conflict';

/**
 * 올린 동아리 값이 지금(앱에서 넣었거나 전에 올린) 동아리를 바꾸는 학생의 수와 짧은 학번 목록(검토 2회차 Y11).
 * 바뀌는 학생이 없으면 undefined
 */
export function clubReplacedText(changes: { id: string; kind: MidKind; before: string }[]): string | undefined {
  const ids: string[] = [];
  changes.forEach((c) => {
    if (c.kind === 'update' && c.before && ids.indexOf(c.id) < 0) ids.push(c.id);
  });
  if (!ids.length) return undefined;
  return `올린 동아리 값이 지금 동아리를 바꾸는 학생이 ${ids.length}명 있습니다(${ids.slice(0, 8).join(', ')}${ids.length > 8 ? ' 외' : ''}). 앱에서 넣어 둔 동아리도 올린 값으로 바뀝니다.`;
}

export interface IDetailChange {
  s: IStudentDetail;
  kind: MidKind;
  /** 바뀌는 칸 이름 */
  fields: string[];
  /** conflict: 같은 학번의 다른 이름 */
  other?: string;
}

const DETAIL_FIELDS: { k: 'email' | 'birth' | 'phone' | 'parentPhone' | 'note'; label: string }[] = [
  { k: 'email', label: 'MS 계정' },
  { k: 'birth', label: '생년월일' },
  { k: 'phone', label: '학생 전화' },
  { k: 'parentPhone', label: '보호자 전화' },
  { k: 'note', label: '비고' }
];

/**
 * 한 반 파일(prev)에 올린 학생(upload, 그 반 학생만)을 합친다. 올린 칸이 비어 있으면 지금 값을 그대로 둔다(지우지 않음).
 * 같은 학번에 다른 이름 학생이 있으면 건너뛴다(conflict). 단 그 학생을 담임이 '빠짐'으로 뺐으면 새 학생으로 더한다(번호 재사용).
 */
export function mergeDetailList(
  prev: IStudentDetail[],
  upload: IStudentDetail[],
  roster?: IStudent[]
): { students: IStudentDetail[]; changes: IDetailChange[] } {
  const students = prev.map((p) => ({ ...p }));
  const changes: IDetailChange[] = [];
  // 학생 시트(roster) 같은 학번 학생의 이름·비고 정식 이름이면 두 이름이 달라도 같은 학생(9회차 R9F-6)
  const byRoster = (id: string, a: string, b: string): boolean =>
    !!roster && roster.some((r) => toStudentId(r) === id && sameStudentName(r, a) && sameStudentName(r, b));
  for (const u of upload) {
    const same = students.find((p) => p.id === u.id && (sq(p.name) === sq(u.name) || byRoster(u.id, p.name, u.name)));
    if (same) {
      const fields: string[] = [];
      DETAIL_FIELDS.forEach((f) => {
        const v = (u[f.k] || '').trim();
        if (v && v !== (same[f.k] || '').trim()) {
          same[f.k] = v;
          fields.push(f.label);
        }
      });
      changes.push({ s: same, kind: fields.length ? 'update' : 'same', fields });
      continue;
    }
    const others = students.filter((p) => p.id === u.id);
    const live = others.filter((p) => p.mark !== '빠짐');
    if (live.length) {
      changes.push({ s: u, kind: 'conflict', fields: [], other: live.map((p) => p.name).join(', ') });
      continue;
    }
    const add: IStudentDetail = { ...u };
    delete add.mark;
    students.push(add);
    changes.push({ s: add, kind: 'add', fields: DETAIL_FIELDS.filter((f) => !!(u[f.k] || '').trim()).map((f) => f.label) });
  }
  students.sort((a, b) => a.num - b.num);
  return { students, changes };
}

// ---------------------------------------------------------------- 동아리 합치기

export interface IClubChange {
  id: string;
  name: string;
  kind: MidKind;
  before: string;
  after: string;
  other?: string;
}

const clubText = (rows: IClubRow[]): string =>
  rows
    .map((c) => `${c.club}${c.teachers.length ? `(${c.teachers.map((t) => t.name).join(', ')})` : ''}`)
    .join(' · ');
const clubSig = (rows: IClubRow[]): string =>
  rows
    .map((c) => `${c.club}|${c.teachers.map((t) => `${t.name}/${t.email || ''}`).join(',')}`)
    .sort()
    .join(';');

/** 올린 학생의 동아리 줄만 바꾼다(그 학생의 지금 줄을 빼고 올린 줄을 넣음). 다른 학생 줄은 그대로 */
export function mergeClubList(prev: IClubRow[], upload: IClubRow[]): { list: IClubRow[]; changes: IClubChange[] } {
  let list = prev.slice();
  const changes: IClubChange[] = [];
  const ids: string[] = [];
  upload.forEach((u) => {
    if (ids.indexOf(u.id) < 0) ids.push(u.id);
  });
  for (const id of ids) {
    const mine = upload.filter((u) => u.id === id);
    const name = mine[mine.length - 1].name;
    const names = Array.from(new Set(mine.map((m) => sq(m.name)).filter((n) => !!n)));
    if (names.length > 1) {
      changes.push({ id, name, kind: 'conflict', before: '', after: clubText(mine), other: `올린 파일에 같은 학번으로 다른 이름(${Array.from(new Set(mine.map((m) => m.name))).join(', ')})이 적혀 있습니다` });
      continue;
    }
    const nowRows = list.filter((p) => p.id === id);
    const sameName = nowRows.filter((p) => !sq(p.name) || !sq(name) || sq(p.name) === sq(name));
    const diff = nowRows.filter((p) => sameName.indexOf(p) < 0);
    if (diff.length && !sameName.length) {
      changes.push({ id, name, kind: 'conflict', before: clubText(diff), after: clubText(mine), other: `이 학번에 다른 학생(${Array.from(new Set(diff.map((p) => p.name))).join(', ')})이 있습니다` });
      continue;
    }
    const before = clubText(sameName);
    const kind: MidKind = !sameName.length ? 'add' : clubSig(sameName) === clubSig(mine) ? 'same' : 'update';
    if (kind !== 'same') {
      // 지금 그 학생 줄이 있던 자리에 넣는다(파일 순서가 크게 바뀌지 않게)
      const at = sameName.length ? list.indexOf(sameName[0]) : -1;
      list = list.filter((p) => sameName.indexOf(p) < 0);
      const pos = at >= 0 ? Math.min(at, list.length) : list.length;
      list.splice(pos, 0, ...mine.map((m) => ({ ...m, teachers: m.teachers.slice() })));
    }
    changes.push({ id, name, kind, before, after: clubText(mine) });
  }
  return { list, changes };
}

/** 동아리 목록 한 줄의 바뀜(학기 중 다시 올리기, 2.3.0) */
export interface IClubDirChange {
  club: string;
  kind: 'add' | 'update' | 'same';
  before: string;
  after: string;
}

const dirText = (d: IClubInfo | undefined): string =>
  d ? [d.teachers.map((t) => t.name).join(', ') || '담당 교사 없음', d.place].filter((x) => !!x).join(' · ') : '';

/**
 * 동아리 목록 합치기: 올린 동아리만 더하거나 고친다(비운 칸은 지금 값 그대로). 목록에 없는 동아리는 그대로.
 * rows: 2.2 이전 모양으로 올린 학생 줄(지도 교사 있음). 목록에 없는 동아리는 그 지도 교사로 새 줄을 만든다.
 */
export function mergeClubDir(prev: IClubInfo[], upload: IClubInfo[], rows: IClubRow[] = []): { dir: IClubInfo[]; changes: IClubDirChange[] } {
  const dir = prev.map((d) => ({ ...d, teachers: d.teachers.map((t) => ({ ...t })) }));
  const changes: IClubDirChange[] = [];
  const find = (club: string): IClubInfo | undefined => dir.filter((d) => clubKey(d.club) === clubKey(club))[0];
  upload.forEach((u) => {
    const cur = find(u.club);
    if (!cur) {
      const d = { club: u.club, teachers: u.teachers.map((t) => ({ ...t })), place: u.place || '' };
      dir.push(d);
      changes.push({ club: u.club, kind: 'add', before: '', after: dirText(d) });
      return;
    }
    const before = dirText(cur);
    if (u.teachers.length) {
      // 이메일을 비워 올렸으면 같은 이름 선생님의 지금 이메일을 둔다
      cur.teachers = u.teachers.map((t) => (t.email ? { ...t } : cur.teachers.filter((c) => c.name === t.name)[0] || { ...t }));
    }
    if (u.place) cur.place = u.place;
    const after = dirText(cur);
    changes.push({ club: cur.club, kind: before === after && JSON.stringify(cur.teachers) === JSON.stringify(prev.filter((p) => clubKey(p.club) === clubKey(cur.club))[0].teachers) ? 'same' : 'update', before, after });
  });
  rows.forEach((r) => {
    if (!r.teachers.length || find(r.club)) return;
    const d = { club: r.club, teachers: r.teachers.map((t) => ({ ...t })), place: r.place || '' };
    dir.push(d);
    changes.push({ club: r.club, kind: 'add', before: '', after: dirText(d) });
  });
  return { dir, changes };
}

// ---------------------------------------------------------------- 수강(학생편성현황) 합치기

interface IEnrollCols {
  grade: number;
  cls: number;
  num: number;
  name: number;
  course: number;
  room: number;
  year: number;
  sem: number;
}

function enrollCols(header: string[]): IEnrollCols {
  const ks = header.map(key);
  const find = (...names: string[]): number => {
    for (const n of names) {
      const i = ks.indexOf(key(n));
      if (i >= 0) return i;
    }
    return -1;
  };
  return {
    grade: find('계열/학년/학과', '학년'),
    cls: find('반'),
    num: find('번호'),
    name: find('성명', '이름'),
    course: find('개설과목(학점)', '개설과목', '과목'),
    room: find('개설강의실', '강의실'),
    year: find('학년도'),
    sem: find('학기')
  };
}

export interface IEnrollStudent {
  grade: number;
  cls: number;
  num: number;
  name: string;
  /** 이 학생의 수강 줄(올린 시트 머리글 순서) */
  rows: string[][];
  /** 같은 번호에 적힌 다른 이름 */
  clash?: string[];
  /** 이 학생 줄인데 개설강의실이 빈 줄(엑셀 줄 번호): 수업이 조용히 빠지지 않게 이 학생은 건너뜀 */
  blank?: number[];
}

const sKey = (g: number, c: number, n: number): string => `${g}|${c}|${n}`;
export const enrollLabel = (s: { grade: number; cls: number; num: number; name: string }): string => `${s.grade}-${s.cls} ${s.num}번 ${s.name}`;

/** 수강 시트 → 학생별 줄. 학년·반·번호·성명·개설강의실이 빈 줄은 bad로 센다 */
export function enrollStudents(rows: string[][]): { header: string[]; cols: IEnrollCols; students: IEnrollStudent[]; bad: number[] } {
  const h = targetHeader(rows, 'enroll');
  if (h < 0) throw new Error("수강 시트에서 '반·번호·성명·개설강의실' 머리글을 찾지 못했습니다.");
  const header = rows[h].map((v) => String(v || '').trim());
  const cols = enrollCols(header);
  const students: IEnrollStudent[] = [];
  const by: { [k: string]: IEnrollStudent } = {};
  const bad: number[] = [];
  const cell = (r: string[], i: number): string => (i >= 0 ? String(r[i] || '').trim() : '');
  for (let r = h + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    if (!row.some((v) => String(v || '').trim())) continue;
    const g = numOf(cell(row, cols.grade));
    const c = numOf(cell(row, cols.cls));
    const n = numOf(cell(row, cols.num));
    const name = cell(row, cols.name);
    const okKey = g >= 1 && g <= 3 && c >= 1 && n >= 1 && !!name;
    if (!okKey) {
      bad.push(r + 1);
      continue;
    }
    const k = sKey(g, c, n);
    let s = by[k];
    if (!s) {
      s = by[k] = { grade: g, cls: c, num: n, name, rows: [] };
      students.push(s);
    } else if (sq(s.name) !== sq(name)) {
      // 같은 번호에 다른 이름: 아래에서 이 학생은 건너뜀
      s.clash = s.clash || [];
      if (s.clash.indexOf(name) < 0) s.clash.push(name);
    }
    if (!cell(row, cols.room)) {
      (s.blank = s.blank || []).push(r + 1);
      continue;
    }
    s.rows.push(row.map((v) => String(v || '').trim()));
  }
  return { header, cols, students, bad };
}

export interface IEnrollChange {
  grade: number;
  cls: number;
  num: number;
  name: string;
  kind: MidKind;
  before: string[];
  after: string[];
  other?: string;
  /** 지금 수업(이동반 편성)에 없는 강의실 */
  unknownRooms?: string[];
  /** 새로 넣는 학생인데 같은 이름이 다른 반·번호에 있음(반을 옮긴 학생이면 옛 줄이 남음) */
  elsewhere?: string[];
}

/**
 * 수강을 저장한 뒤 되돌리는 방법. '바꾸기 전으로 되돌리기' 단추는 가장 최근 바꾸기 하나만 되돌리므로,
 * 같은 저장에서 센스쿨 계정도 이어서 바꿨으면(senAfter) 수강은 보관본으로 되돌린다고 알린다
 */
export function enrollUndoText(backup: string | undefined, senAfter: boolean): string {
  const files = '학생 정보·동아리는 되돌리기 대상이 아니며 SharePoint 버전 기록에 남습니다';
  return senAfter
    ? `수강을 되돌리려면 학생 통합 자료와 같은 폴더의 보관${backup ? ` › ${backup}` : ' 폴더 보관본'}에서 '수강' 시트 내용을 학생 통합 자료로 옮겨 넣습니다('바꾸기 전으로 되돌리기' 단추는 함께 저장한 센스쿨 계정만 되돌립니다. ${files}).`
    : `되돌리려면 '🗓️ 새 학년도 한 번에 바꾸기' 화면 맨 위의 '바꾸기 전으로 되돌리기'를 누릅니다(${files}).`;
}

export interface IEnrollMerge {
  /** 통합 자료 시트 머리글(첫 빈 칸 뒤부터, 끝 빈 칸 뺌) — INySheetPlan.header */
  header: string[];
  /** 합친 뒤 시트 전체 줄(header 순서) */
  rows: string[][];
  /** 합치기 전 줄 수 */
  before: number;
  changes: IEnrollChange[];
  warnings: string[];
}

const courseText = (row: string[], c: IEnrollCols): string => {
  const course = c.course >= 0 ? String(row[c.course] || '').trim() : '';
  const room = c.room >= 0 ? String(row[c.room] || '').trim() : '';
  return course ? `${course.replace(/\(\d+\)$/, '')}(${room})` : room;
};

/**
 * 학생 통합 자료의 '수강' 시트(target, sheetToRows 모양)에 올린 수강(upload)을 합친다.
 * 올린 학생마다: 지금 그 학생(학년·반·번호·이름이 같은) 줄을 모두 빼고 올린 줄을 그 자리에 넣는다. 다른 학생 줄은 그대로.
 * 같은 학년·반·번호에 다른 이름 학생 줄이 있으면 그 학생은 건너뛴다(conflict).
 * knownRoom: 그 학년의 개설강의실이 지금 수업에 있는가(없으면 알림만).
 * year: 고른 학년도(학년도 칸을 비워 올린 줄에 채움). 없으면 지금 시트에서 많이 쓰인 학년도.
 */
export function mergeEnrollSheet(
  target: string[][],
  upload: string[][],
  knownRoom?: (grade: number, room: string) => boolean,
  year?: number
): IEnrollMerge {
  const h = targetHeader(target, 'enroll');
  if (h < 0) throw new Error("학생 통합 자료의 '수강' 시트에서 머리글 줄을 찾지 못했습니다.");
  const full = target[h].map((v) => String(v || '').trim());
  const first = Math.max(0, full.findIndex((v) => v !== ''));
  const header = full.slice(first);
  while (header.length && !header[header.length - 1]) header.pop();
  const tc = enrollCols(header);
  const missing = (['grade', 'cls', 'num', 'name', 'room'] as const).filter((k) => tc[k] < 0);
  if (missing.length) throw new Error(`학생 통합 자료의 '수강' 시트에 학년·반·번호·성명·개설강의실 열이 모두 있어야 합니다.`);
  const cur = target
    .slice(h + 1)
    .map((r) => header.map((_, i) => String((r || [])[first + i] || '').trim()))
    .filter((r) => r.some((v) => v));
  const before = cur.length;
  // 머리글 밖(왼쪽·오른쪽) 칸에 자료가 있으면 줄을 끼우거나 빼는 순간 그 칸이 다른 학생 줄에 붙는다: 바꾸지 않음
  const outside = target.slice(h + 1).some((r) => (r || []).some((v, i) => (i < first || i >= first + header.length) && String(v || '').trim() !== ''));
  if (outside) throw new Error("학생 통합 자료의 '수강' 시트에 머리글이 없는 칸에도 자료가 있어, 줄이 어긋나지 않도록 수강은 바꾸지 않습니다. 그 칸에 머리글을 적거나 '수업·시간표·명단 통째로 바꾸기'를 써 주세요.");
  const up = enrollStudents(upload);
  const uc = up.cols;
  const warnings: string[] = [];
  if (up.bad.length) warnings.push(`수강 시트 ${up.bad.slice(0, 10).join('·')}번째 줄은 학년·반·번호·성명 중 빈 칸이 있어 읽지 않았습니다.`);

  // 지금 시트에서 많이 쓰인 값(학년도·학기 칸을 비워 올렸을 때 채움)
  const common = (i: number): string => {
    if (i < 0) return '';
    const cnt: { [v: string]: number } = {};
    cur.forEach((r) => {
      if (r[i]) cnt[r[i]] = (cnt[r[i]] || 0) + 1;
    });
    return Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0] || '';
  };
  // 학년도 칸을 비워 올렸으면 고른 학년도로 채운다(지금 시트에서 많이 쓰인 학년도가 지난해일 수 있음, 검토 9회차 J1)
  const fillYear = year !== undefined ? String(year) : common(tc.year);
  const fillSem = common(tc.sem);
  // 학년 칸 모양(나이스 '계열/학년/학과' 칸 글자)을 같은 학년 지금 줄에서 따른다
  const gradeText = (g: number): string => {
    const r = cur.find((x) => numOf(x[tc.grade]) === g);
    return r ? r[tc.grade] : String(g);
  };
  const upHeaderKeys = up.header.map(key);
  const toTarget = (src: string[], s: IEnrollStudent): string[] =>
    header.map((hname, i) => {
      if (i === tc.grade) return gradeText(s.grade);
      if (i === tc.cls) return String(s.cls);
      if (i === tc.num) return String(s.num);
      if (i === tc.name) return s.name;
      if (i === tc.room) return String(src[uc.room] || '').trim();
      if (i === tc.course && uc.course >= 0) return String(src[uc.course] || '').trim();
      if (i === tc.year) return (uc.year >= 0 && String(src[uc.year] || '').trim()) || fillYear;
      if (i === tc.sem) return (uc.sem >= 0 && String(src[uc.sem] || '').trim()) || fillSem;
      const j = upHeaderKeys.indexOf(key(hname));
      return j >= 0 ? String(src[j] || '').trim() : '';
    });

  let rows = cur.slice();
  const changes: IEnrollChange[] = [];
  for (const s of up.students) {
    if (s.clash) {
      changes.push({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, kind: 'conflict', before: [], after: [], other: `올린 파일에 같은 번호로 다른 이름(${[s.name].concat(s.clash).join(', ')})이 적혀 있습니다` });
      continue;
    }
    if (s.blank) {
      changes.push({ grade: s.grade, cls: s.cls, num: s.num, name: s.name, kind: 'conflict', before: [], after: [], other: `수강 시트 ${s.blank.join('·')}번째 줄의 개설강의실이 비어 있습니다(그 수업이 빠지지 않게 이 학생은 저장하지 않음)` });
      continue;
    }
    const at = (r: string[]): boolean => numOf(r[tc.grade]) === s.grade && numOf(r[tc.cls]) === s.cls && numOf(r[tc.num]) === s.num;
    const mine = rows.filter((r) => at(r) && sq(r[tc.name]) === sq(s.name));
    const others = rows.filter((r) => at(r) && sq(r[tc.name]) !== sq(s.name));
    const after = s.rows.map((r) => courseText(toTarget(r, s), tc));
    const unknownRooms = knownRoom ? Array.from(new Set(s.rows.map((r) => String(r[uc.room] || '').trim()).filter((rm) => !knownRoom(s.grade, rm)))) : [];
    if (others.length && !mine.length) {
      changes.push({
        grade: s.grade,
        cls: s.cls,
        num: s.num,
        name: s.name,
        kind: 'conflict',
        before: others.map((r) => courseText(r, tc)),
        after,
        other: `이 번호에 다른 학생(${Array.from(new Set(others.map((r) => r[tc.name]))).join(', ')}) 줄이 이미 있습니다`
      });
      continue;
    }
    const beforeList = mine.map((r) => courseText(r, tc));
    const newRows = s.rows.map((r) => toTarget(r, s));
    const same = mine.length === newRows.length && mine.map((r) => r.join('\u0001')).sort().join('\u0002') === newRows.map((r) => r.join('\u0001')).sort().join('\u0002');
    const kind: MidKind = !mine.length ? 'add' : same ? 'same' : 'update';
    const elsewhere =
      kind === 'add'
        ? Array.from(
            new Set(
              rows
                .filter((r) => sq(r[tc.name]) === sq(s.name) && !at(r))
                .map((r) => `${numOf(r[tc.grade])}-${numOf(r[tc.cls])} ${numOf(r[tc.num])}번`)
            )
          )
        : [];
    if (kind !== 'same') {
      let pos = mine.length ? rows.indexOf(mine[0]) : -1;
      rows = rows.filter((r) => mine.indexOf(r) < 0);
      if (pos < 0) {
        // 같은 반 뒤쪽 번호 앞(없으면 같은 반 끝, 그것도 없으면 시트 끝)
        const later = rows.findIndex((r) => numOf(r[tc.grade]) === s.grade && numOf(r[tc.cls]) === s.cls && numOf(r[tc.num]) > s.num);
        if (later >= 0) pos = later;
        else {
          let last = -1;
          rows.forEach((r, i) => {
            if (numOf(r[tc.grade]) === s.grade && numOf(r[tc.cls]) === s.cls) last = i;
          });
          pos = last >= 0 ? last + 1 : rows.length;
        }
      } else pos = Math.min(pos, rows.length);
      rows.splice(pos, 0, ...newRows);
    }
    changes.push({
      grade: s.grade,
      cls: s.cls,
      num: s.num,
      name: s.name,
      kind,
      before: beforeList,
      after,
      unknownRooms: unknownRooms.length ? unknownRooms : undefined,
      elsewhere: elsewhere.length ? elsewhere : undefined
    });
  }
  return { header, rows, before, changes, warnings };
}

/** 합친 결과가 다른 학생 줄을 잃지 않았는가(저장 전 마지막 확인) */
export function enrollKeepsOthers(m: IEnrollMerge, target: string[][]): boolean {
  const h = targetHeader(target, 'enroll');
  const full = target[h].map((v) => String(v || '').trim());
  const first = Math.max(0, full.findIndex((v) => v !== ''));
  const tc = enrollCols(m.header);
  const touched: { [k: string]: true } = {};
  m.changes.filter((c) => c.kind === 'add' || c.kind === 'update').forEach((c) => (touched[`${sKey(c.grade, c.cls, c.num)}|${sq(c.name)}`] = true));
  const sig = (r: string[]): string => r.join('\u0001');
  const have: { [s: string]: number } = {};
  m.rows.forEach((r) => (have[sig(r)] = (have[sig(r)] || 0) + 1));
  const rows = target
    .slice(h + 1)
    .map((r) => m.header.map((_, i) => String((r || [])[first + i] || '').trim()))
    .filter((r) => r.some((v) => v));
  for (const r of rows) {
    const k = `${sKey(numOf(r[tc.grade]), numOf(r[tc.cls]), numOf(r[tc.num]))}|${sq(r[tc.name])}`;
    if (touched[k]) continue;
    if (!have[sig(r)]) return false;
    have[sig(r)]--;
  }
  return true;
}
