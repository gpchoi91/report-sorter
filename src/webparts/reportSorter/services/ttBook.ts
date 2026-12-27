import type * as ExcelJSType from 'exceljs';
import { loadExcelJS, loadWorkbook, sheetToRows, visibleFirst } from './excelSplit';
import { toArrayBuffer } from './graph';
import { DAYS } from './schedule';
import { ITtDraft, ITtJob, ITtPlan, allSlots, idleOf, staffOf, blockAt, blockSlots, clsKey, clsName, fixedAt, gradesOf, isBlk, isJoin, jobMap, missName, newJobId, pairsOf, parseRange, rangeText, roomNo, seatRoom, sortJobs, teacherSeats, teachersOf, whyMissed } from './ttMake';

/**
 * 시간표 짜기의 엑셀: 시수 양식(받기·올리기)과 다 짠 시간표 받기.
 * 받는 시간표는 선생님 통합 자료의 교사·학급 시간표와 같은 모양이라 새 학기에 그대로 바꿔 넣을 수 있다(schedule.ts의 parseSchedule이 읽음).
 */

const HEAD = ['선생님', '학년', '과목', '반 또는 묶음', '한 주 시간', '강의실', '이어서(주 몇 번)', '합반'];
const EDGE: Partial<ExcelJSType.Borders> = { top: { style: 'thin', color: { argb: 'FFD4D8E5' } }, left: { style: 'thin', color: { argb: 'FFD4D8E5' } }, bottom: { style: 'thin', color: { argb: 'FFD4D8E5' } }, right: { style: 'thin', color: { argb: 'FFD4D8E5' } } };
const FILL = (argb: string): ExcelJSType.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const MID: Partial<ExcelJSType.Alignment> = { horizontal: 'center', vertical: 'middle', wrapText: true };

const roomsText = (j: ITtJob): string => {
  if (!isBlk(j) || !j.rooms) return '';
  const l = j.blk.map((b) => j.rooms![b] || '');
  if (l.every((x) => x === l[0])) return l[0];
  return j.blk.filter((b) => j.rooms![b]).map((b) => `${b}:${j.rooms![b]}`).join(', ');
};

/** 시수 양식: 지금 채워 둔 시수를 그대로 적어 준다(비었으면 보기 두 줄은 '적는 방법'에만) */
export async function buildHoursBook(d: ITtDraft): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const s = wb.addWorksheet('시수', { views: [{ state: 'frozen', ySplit: 1 }] });
  s.addRow(HEAD);
  [14, 8, 14, 18, 12, 24, 18, 8].forEach((w, i) => (s.getColumn(i + 1).width = w));
  d.jobs.forEach((j) => s.addRow([j.t, j.g, j.sub, isBlk(j) ? j.blk.join(', ') : rangeText(j.cls), j.h, roomsText(j), pairsOf(j) || '', isJoin(j) ? 'O' : '']));
  // 이름만 골라 둔 분은 이름을 적어 준다(나머지 칸을 채우면 됨)
  idleOf(d).forEach((t) => s.addRow([t].concat(HEAD.slice(1).map(() => ''))));
  // '1~3'이 날짜로 바뀌지 않게 글자 칸으로
  for (const c of [4, 6]) s.getColumn(c).numFmt = '@';
  s.eachRow((r, i) =>
    r.eachCell({ includeEmpty: true }, (c) => {
      c.border = EDGE;
      c.alignment = MID;
      if (i === 1) {
        c.font = { bold: true };
        c.fill = FILL('FFEEF0FC');
      }
    })
  );
  const h = wb.addWorksheet('적는 방법');
  h.getColumn(1).width = 90;
  [
    '한 줄에 한 선생님의 한 과목을 적습니다. 과목이 여러 개면 줄을 나눠 적습니다.',
    "반 수업은 '반 또는 묶음' 칸에 반을 적습니다. 보기: 1~3, 5",
    "선택과목은 묶음 글자를 적습니다. 보기: A, C, D",
    "'한 주 시간'은 한 반(한 묶음)에 일주일 몇 시간인지 적습니다. 다 더한 시간이 아닙니다.",
    "'강의실'은 선택과목만 적습니다. 비워도 됩니다. 묶음마다 다르면 A:301, C:302처럼 적습니다.",
    "'이어서(주 몇 번)'은 두 시간을 붙여서 하는 것이 일주일에 몇 번인지 적습니다. 없으면 비웁니다. 보기: 한 주 3시간인데 두 시간을 붙이고 한 시간은 따로 하면 1",
    "'합반'은 적은 반을 모두 한꺼번에 가르칠 때만 O를 적습니다. 선생님 시수는 한 번만 셉니다.",
    "앱에서 '엑셀로 올리기'를 누르면 '시수' 시트에 적은 것으로 모두 바뀝니다."
  ].forEach((t) => (h.addRow([t]).getCell(1).alignment = { wrapText: true, vertical: 'middle' }));
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

interface IHoursBook {
  jobs: ITtJob[];
  bad: string[];
  /** 이름만 적힌 분(양식에 미리 적어 준 이름을 아직 안 채운 것) */
  names: string[];
}
/** 글자 표에서 시수를 읽는다. 못 읽은 줄은 까닭과 함께(하나라도 있으면 바꾸지 않게 화면이 막는다) */
export function readHoursRows(rows: string[][], old?: ITtDraft): IHoursBook {
  const at = rows.findIndex((r) => r.some((c) => /선생님|교사|성명/.test(c)) && r.some((c) => /과목/.test(c)));
  if (at < 0) return { jobs: [], names: [], bad: ["머리글 줄(선생님, 학년, 과목, 반 또는 묶음, 한 주 시간)을 찾지 못했습니다. '엑셀 양식 받기'로 받은 파일에 적어 주세요."] };
  const col = (re: RegExp): number => rows[at].findIndex((c) => re.test(c.replace(/\s/g, '')));
  const ct = col(/^(선생님|교사|성명)/);
  const cg = col(/^학년/);
  const cs = col(/^과목/);
  const cc = col(/^(반|묶음)/);
  const ch = col(/^(한주시간|시간|시수|주당)/);
  const cr = col(/강의실|장소/);
  const cp = col(/^이어서|^연강/);
  const cj = col(/^합반/);
  const lost = [[ct, '선생님'], [cg, '학년'], [cs, '과목'], [cc, '반 또는 묶음'], [ch, '한 주 시간']].filter((x) => (x[0] as number) < 0).map((x) => x[1]);
  if (lost.length) return { jobs: [], names: [], bad: [`'${lost.join("', '")}' 칸이 없습니다.`] };
  const jobs: ITtJob[] = [];
  const bad: string[] = [];
  const names: string[] = [];
  // 맨 아래에 적은 '합계'나 안내 글을 선생님으로 넣지 않게
  const isName = (t: string): boolean => (!!old && staffOf(old).indexOf(t) >= 0) || (/^[가-힣A-Za-z]{2,12}(\([^()]{1,10}\))?$/.test(t) && !/^(합계|소계|총계|총합|누계|평균|비고|참고|안내)$/.test(t));
  rows.slice(at + 1).forEach((r, i) => {
    const v = (c: number): string => (c < 0 ? '' : String(r[c] || '').trim());
    if (![ct, cg, cs, cc, ch].some((c) => v(c))) return;
    const line = `${at + i + 2}번째 줄`;
    const t = v(ct).replace(/\s*선생님$/, '');
    const g = Number((/^([1-3])(학년)?$/.exec(v(cg)) || [])[1]);
    const sub = v(cs);
    const h = Number(v(ch).replace(/시간$/, ''));
    const who = v(cc).toUpperCase().replace(/묶음/g, '').trim();
    const blk = /^[A-H](\s*[,·/\s]\s*[A-H])*$/.test(who) ? who.split(/[,·/\s]+/).filter((x, k, l) => l.indexOf(x) === k).sort() : [];
    const cls = blk.length ? [] : parseRange(who);
    const pt = v(cp).replace(/번$/, '');
    const pair = !pt || /^[xX-]$/.test(pt) ? 0 : /^[oO○ㅇ]$/.test(pt) ? Math.floor(h / 2) : Number(pt);
    const join = /^([oO○ㅇ]|예|합반)$/.test(v(cj));
    if (isName(t) && ![cg, cs, cc, ch, cr, cp, cj].some((c) => v(c))) names.push(t);
    else if (!t || !sub) bad.push(`${line}: 선생님이나 과목이 비었습니다.`);
    else if (!g) bad.push(`${line}(${t}): 학년은 1, 2, 3 가운데 하나로 적어 주세요.`);
    else if (!cls || (!cls.length && !blk.length) || cls.some((c) => c > 20)) bad.push(`${line}(${t}): 반은 1~3, 5처럼, 묶음은 A, C처럼 적어 주세요.`);
    else if (!(h >= 1 && h <= 15 && Math.floor(h) === h)) bad.push(`${line}(${t}): 한 주 시간은 1~15 사이 숫자로 적어 주세요.`);
    else if (!(pair >= 0 && pair <= Math.min(5, Math.floor(h / 2)) && Math.floor(pair) === pair)) bad.push(`${line}(${t}): 이어서는 한 주 ${h}시간이면 ${Math.min(5, Math.floor(h / 2))}번까지 적을 수 있습니다.`);
    else if (join && cls.length < 2) bad.push(`${line}(${t}): 합반은 반을 두 개 이상 적은 줄에만 쓸 수 있습니다.`);
    else {
      const j: ITtJob = { id: newJobId(), t, sub, g, cls, blk, h, ...(pair ? { pair } : {}), ...(join ? { join } : {}) };
      if (blk.length) {
        j.rooms = {};
        const text = v(cr);
        const pairs = text.split(',').map((x) => /^\s*([A-H])\s*:\s*(.+?)\s*$/.exec(x)).filter((x): x is RegExpExecArray => !!x);
        if (pairs.length) pairs.forEach((m) => (j.rooms![m[1]] = m[2]));
        else if (text) blk.forEach((b) => (j.rooms![b] = text));
        // 두 분이 나눠 맡는 시간은 양식에 칸이 없으므로 앱에 있던 것을 이어 쓴다
        const was = old && old.jobs.find((x) => x.t === t && x.g === g && x.sub === sub && x.h === h && x.blk.join() === blk.join());
        if (was && was.parts) j.parts = was.parts;
      }
      jobs.push(j);
    }
  });
  if (!jobs.length && !bad.length) bad.push('적힌 시수가 없습니다.');
  return { jobs, bad, names };
}
export async function readHoursBook(name: string, data: ArrayBuffer, old?: ITtDraft): Promise<IHoursBook> {
  const wb = await loadWorkbook(name, data);
  const ws = wb.getWorksheet('시수') || visibleFirst(wb.worksheets)[0];
  if (!ws) return { jobs: [], names: [], bad: ['엑셀에 시트가 없습니다.'] };
  return readHoursRows(sheetToRows(ws), old);
}
/** 읽은 시수로 바꾼 초안(조건은 그대로, 반이 더 많으면 반 수를 늘림). 이름만 골라 둔 분은 엑셀에 없어도 남긴다 */
export function withJobs(d: ITtDraft, jobs: ITtJob[], names: string[] = []): ITtDraft {
  const classes = { ...d.classes };
  jobs.forEach((j) => j.cls.forEach((c) => (classes[j.g] = Math.max(classes[j.g] || 0, c))));
  const next: ITtDraft = { ...d, classes, jobs, names: idleOf(d).concat(names), plan: undefined };
  sortJobs(next);
  return next;
}

/** 학급 시간표 칸 글자 */
export function classCell(d: ITtDraft, plan: ITtPlan, g: number, c: number, slot: string): string {
  const f = fixedAt(d, g, slot);
  if (f) return f.name;
  const b = blockAt(plan, g, slot);
  if (b) {
    // 우리 반 교실에서 하는 선택과목이 있으면 그 과목을, 없으면 묶음 글자만(지금 쓰는 시간표와 같은 방식)
    const here = d.jobs.find((j) => j.g === g && j.blk.indexOf(b) >= 0 && j.rooms && j.rooms[b] === roomNo(g, c) && blockSlots(plan, j, b).indexOf(slot) >= 0);
    return here ? `${b}_${here.sub} ${here.t}` : b;
  }
  const j = jobMap(d)[(plan.cells[clsKey(g, c)] || {})[slot]];
  return j ? `${j.sub} ${j.t}` : '';
}
/** 교사 시간표 칸 글자(한 선생님의 칸 → 글자) */
export function teacherCells(d: ITtDraft, plan: ITtPlan): { [t: string]: { [slot: string]: string } } {
  const seats = teacherSeats(d, plan);
  const out: { [t: string]: { [slot: string]: string } } = {};
  teachersOf(d).forEach((t) => {
    out[t] = {};
    Object.keys(seats[t] || {}).forEach((s) => (out[t][s] = seats[t][s].map((x) => `${x.b ? seatRoom(x) : roomNo(x.job.g, x.c!)} ${x.b ? `${x.b}_` : ''}${x.job.sub}`).join('\n')));
  });
  return out;
}

export async function buildPlanBook(d: ITtDraft, plan: ITtPlan, title: string): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const slots = allSlots(d);
  const sheet = (name: string, first: string, rows: { who: string; cell: (s: string) => string; tone: (s: string) => string | undefined }[]): void => {
    const s = wb.addWorksheet(name, { views: [{ state: 'frozen', xSplit: 1, ySplit: 3 }], pageSetup: { orientation: 'landscape', paperSize: 8 as unknown as ExcelJSType.PaperSize, fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:3' } });
    s.addRow([`${title} ${name}`]);
    const h1 = [first];
    const h2 = [''];
    d.periods.forEach((n, q) => {
      for (let p = 1; p <= n; p++) {
        h1.push(p === 1 ? DAYS[q] : '');
        h2.push(`${p}교시`);
      }
    });
    s.addRow(h1);
    s.addRow(h2);
    rows.forEach((r) => (s.addRow([r.who].concat(slots.map(r.cell))).height = 32));
    s.getColumn(1).width = 11;
    slots.forEach((_, i) => (s.getColumn(i + 2).width = 9));
    s.mergeCells(2, 1, 3, 1);
    let c = 2;
    d.periods.forEach((n) => {
      if (n > 1) s.mergeCells(2, c, 2, c + n - 1);
      c += n;
    });
    s.getRow(1).getCell(1).font = { bold: true, size: 14 };
    for (let r = 2; r <= rows.length + 3; r++) {
      for (let i = 1; i <= slots.length + 1; i++) {
        const cell = s.getRow(r).getCell(i);
        const thick = i > 1 && slots[i - 2].slice(-2) === '-1';
        cell.border = { ...EDGE, ...(thick ? { left: { style: 'medium', color: { argb: 'FF8A90A6' } } } : {}) };
        cell.alignment = MID;
        cell.font = { size: r <= 3 || i === 1 ? 11 : 10, bold: r <= 3 || i === 1 };
        const tone = r <= 3 ? 'FFEEF0FC' : i > 1 ? rows[r - 4].tone(slots[i - 2]) : undefined;
        if (tone) cell.fill = FILL(tone);
      }
    }
  };
  const tc = teacherCells(d, plan);
  sheet('교사 시간표', '교사', teachersOf(d).map((t) => ({ who: t, cell: (s) => tc[t][s] || '', tone: (s) => (/^\S+ [A-H]_/.test(tc[t][s] || '') ? 'FFF1F0FB' : undefined) })));
  const cls: { g: number; c: number }[] = [];
  gradesOf(d).forEach((g) => {
    for (let c = 1; c <= d.classes[g]; c++) cls.push({ g, c });
  });
  sheet('학급 시간표', '학급', cls.map(({ g, c }) => ({ who: clsName(g, c), cell: (s) => classCell(d, plan, g, c, s), tone: (s) => (fixedAt(d, g, s) ? 'FFEDEFF5' : blockAt(plan, g, s) ? 'FFF1F0FB' : undefined) })));
  if (plan.miss.length) {
    const s = wb.addWorksheet('못 넣은 수업');
    s.addRow(['반', '과목', '선생님', '시간', '까닭']);
    const jm = jobMap(d);
    plan.miss.forEach((m) => jm[m.job] && s.addRow([missName(jm[m.job], m.c), jm[m.job].sub, jm[m.job].t, m.n, whyMissed(d, plan, m)]));
    [14, 12, 12, 8, 80].forEach((w, i) => (s.getColumn(i + 1).width = w));
    s.getRow(1).font = { bold: true };
  }
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}

