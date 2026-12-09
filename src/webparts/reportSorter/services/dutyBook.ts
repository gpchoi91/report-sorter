import type * as ExcelJSType from 'exceljs';
import { toArrayBuffer } from './graph';
import {
  IDutyDay,
  IDutyKind,
  IDutySlot,
  IDutyTeacher,
  NO_DUTY,
  REQUEST_HEADERS,
  REQUEST_SHEET,
  ROSTER_HEADERS,
  ROSTER_SHEET,
  TEACHER_SHEET,
  IDutyRequest,
  REQ_FIELDS,
  dowOf,
  entriesOf,
  shortDay
} from './duty';
import { colName } from './enrollment';
import { cellText } from './excelSplit';

let excelPromise: Promise<typeof ExcelJSType> | undefined;
export function loadExcelJS(): Promise<typeof ExcelJSType> {
  if (!excelPromise) {
    excelPromise = import(/* webpackChunkName: 'exceljs' */ 'exceljs').then(
      (m) => ((m as unknown as { default?: typeof ExcelJSType }).default || m) as typeof ExcelJSType
    );
  }
  return excelPromise;
}

const ROWS = 6000;
const thin = { style: 'thin' as const, color: { argb: 'FFD0D5DD' } };
const fill = (argb: string): ExcelJSType.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const argb = (hex: string): string => `FF${hex.slice(1).toUpperCase()}`;
/** 지도 색을 옅게(조건부 서식 배경) */
const soft = (hex: string): string => {
  const n = parseInt(hex.slice(1), 16);
  const mix = (c: number): string =>
    Math.round(c + (255 - c) * 0.82)
      .toString(16)
      .padStart(2, '0');
  return `FF${mix((n >> 16) & 255)}${mix((n >> 8) & 255)}${mix(n & 255)}`.toUpperCase();
};

type Validations = { dataValidations: { add: (address: string, v: ExcelJSType.DataValidation) => void } };

/**
 * '지도 당번표.xlsx' 서식.
 *  - 당번표: 한 줄 = 한 사람의 당번(날짜·요일·지도·자리·선생님·비고). 자리 수가 바뀌어도 열은 그대로.
 *    지도·선생님 칸은 목록에서 고르고(명단 밖 이름은 경고 뒤 허용), 오늘 줄은 노란색, 지난 날은 흐리게, 지도마다 색.
 *  - 선생님: 이름·이메일 + 지도별 당번 횟수(수식, 골고루 나눴는지 확인용)
 *  - 변경 요청: 앱이 쓰는 기록(상태별 색)
 *  - 사용 안내
 */
/**
 * '변경 요청' 시트 상태별 줄 색(조건부 서식 식, 배경색). 앱이 쓰는 상태(대기·처리 중·수락·거절·취소)와
 * 그 밖의 글자(앱에서 '확인 필요'로 보임)를 따로 칠한다.
 */
export function requestToneRules(stCol: string): [string, string][] {
  const c = `$${stCol}2`;
  const known = ['대기', '처리 중', '수락', '거절', '취소'];
  return [
    [`${c}="대기"`, 'FFFFEDD5'],
    [`${c}="처리 중"`, 'FFDBEAFE'],
    [`${c}="수락"`, 'FFDCFCE7'],
    [`${c}="거절"`, 'FFF3F4F6'],
    [`${c}="취소"`, 'FFF3F4F6'],
    // 확인 필요: 상태 칸에 앱이 모르는 글자(직접 '확인 필요'라고 적은 것 포함)
    [`AND(${c}<>"",${known.map((k) => `${c}<>"${k}"`).join(',')})`, 'FFFEE2E2']
  ];
}

export async function buildDutyTemplate(
  teachers: IDutyTeacher[],
  kind: IDutyKind,
  init?: { rows: { date: string; slot: string; name: string }[]; requests: IDutyRequest[] }
): Promise<ArrayBuffer> {
  const KINDS = [kind];
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.creator = '대진고 편의 기능';

  // ---------------- 당번표
  const ws = wb.addWorksheet(ROSTER_SHEET, { views: [{ state: 'frozen', ySplit: 1 }], properties: { defaultRowHeight: 20 } });
  const widths: { [h: string]: number } = { 날짜: 13, 요일: 6, 지도: 15, 자리: 16, 선생님: 12, 비고: 28 };
  ws.columns = ROSTER_HEADERS.map((h) => ({ header: h, key: h, width: widths[h] || 12 }));
  ws.getColumn(1).numFmt = 'yyyy-mm-dd';
  ws.getColumn(2).alignment = { horizontal: 'center' };
  const hr = ws.getRow(1);
  hr.height = 24;
  hr.eachCell((c) => {
    c.font = { bold: true };
    c.fill = fill('FFE5E7EB');
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = { bottom: thin };
  });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ROSTER_HEADERS.length } };
  ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:1' };
  const col = (h: string): string => colName(ROSTER_HEADERS.indexOf(h));
  const v = ws as unknown as Validations;
  v.dataValidations.add(`${col('지도')}2:${col('지도')}${ROWS}`, {
    type: 'list',
    allowBlank: true,
    formulae: [`"${KINDS.map((k) => k.name).join(',')}"`],
    showErrorMessage: true,
    errorTitle: '지도 이름',
    error: `${KINDS.map((k) => k.name).join(', ')} 중에서 골라 주세요.`
  });
  v.dataValidations.add(`${col('선생님')}2:${col('선생님')}${ROWS}`, {
    type: 'list',
    allowBlank: true,
    formulae: ['선생님명단'],
    showErrorMessage: true,
    errorStyle: 'warning',
    errorTitle: '명단에 없는 이름',
    error: "'선생님' 시트에 없는 이름입니다. 그래도 넣으려면 '예'를 누르세요."
  });
  const last = colName(ROSTER_HEADERS.length - 1);
  const kc = col('지도');
  ws.addConditionalFormatting({
    ref: `A2:${last}${ROWS}`,
    rules: [
      {
        type: 'expression',
        priority: 1,
        formulae: ['$A2=TODAY()'],
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFF3C4' } }, font: { bold: true } }
      },
      { type: 'expression', priority: 2, formulae: ['AND($A2<>"",$A2<TODAY())'], style: { font: { color: { argb: 'FF9CA3AF' } } } }
    ]
  });
  ws.addConditionalFormatting({
    ref: `${kc}2:${kc}${ROWS}`,
    rules: KINDS.map((k, i) => ({
      type: 'expression' as const,
      priority: 3 + i,
      formulae: [`$${kc}2="${k.name}"`],
      style: { fill: { type: 'pattern' as const, pattern: 'solid' as const, bgColor: { argb: soft(k.color) } } }
    }))
  });

  // ---------------- 선생님
  const ts = wb.addWorksheet(TEACHER_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
  ts.columns = [
    { header: '이름', key: 'name', width: 12 },
    { header: '이메일', key: 'email', width: 30 },
    ...KINDS.map((k, i) => ({ header: `${k.short} 횟수`, key: `k${i}`, width: 12 }))
  ];
  ts.getRow(1).eachCell((c) => {
    c.font = { bold: true };
    c.fill = fill('FFE5E7EB');
    c.alignment = { horizontal: 'center' };
  });
  const sorted = teachers.slice().sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  const R = `${ROSTER_SHEET}!$${kc}:$${kc}`;
  const T = `${ROSTER_SHEET}!$${col('선생님')}:$${col('선생님')}`;
  for (let r = 2; r <= 301; r++) {
    const t = sorted[r - 2];
    const row = ts.getRow(r);
    if (t) {
      row.getCell(1).value = t.name;
      row.getCell(2).value = t.email;
    }
    KINDS.forEach((k, i) => {
      row.getCell(3 + i).value = { formula: `IF($A${r}="","",COUNTIFS(${R},"${k.name}",${T},$A${r}))` } as ExcelJSType.CellFormulaValue;
    });
  }
  const noteCell = ts.getCell(`${colName(3 + KINDS.length)}1`);
  noteCell.value = `※ ${kind.name}에 들어가는 선생님만 적습니다(앱의 당번 정하기 › 👥 이 지도 선생님). 횟수는 당번표 전체 기간 기준입니다.`;
  noteCell.font = { color: { argb: 'FF6B7280' }, italic: true };
  wb.definedNames.add(`'${TEACHER_SHEET}'!$A$2:$A$301`, '선생님명단');

  // 처음 내용(합친 파일에서 나눠 옮길 때)
  if (init)
    init.rows
      .slice()
      .sort((x, y) => (x.date < y.date ? -1 : x.date > y.date ? 1 : 0))
      .forEach((r, i) => {
        const row = ws.getRow(i + 2);
        row.getCell(1).value = new Date(`${r.date}T00:00:00Z`);
        row.getCell(2).value = dowOf(r.date);
        row.getCell(3).value = kind.name;
        row.getCell(4).value = r.slot;
        row.getCell(5).value = r.name;
      });

  // ---------------- 변경 요청
  const rs = wb.addWorksheet(REQUEST_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
  const rw: { [h: string]: number } = {
    번호: 16,
    '요청 일시': 17,
    지도: 13,
    날짜: 12,
    자리: 12,
    사유: 30,
    답변: 30,
    '처리 일시': 17,
    '요청 이메일': 26,
    '바꿀 이메일': 26
  };
  rs.columns = REQUEST_HEADERS.map((h) => ({ header: h, key: h, width: rw[h] || 12 }));
  rs.getRow(1).eachCell((c) => {
    c.font = { bold: true };
    c.fill = fill('FFE5E7EB');
    c.alignment = { horizontal: 'center' };
  });
  rs.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: REQUEST_HEADERS.length } };
  if (init)
    init.requests.forEach((r) =>
      rs.addRow(
        REQUEST_HEADERS.map((h) => {
          const v = r[REQ_FIELDS[h]];
          return v === undefined || v === null ? '' : String(v);
        })
      )
    );
  const stCol = colName(REQUEST_HEADERS.indexOf('상태'));
  const rLast = colName(REQUEST_HEADERS.length - 1);
  rs.addConditionalFormatting({
    ref: `A2:${rLast}${ROWS}`,
    rules: requestToneRules(stCol).map(([formula, c], i) => ({
      type: 'expression' as const,
      priority: i + 1,
      formulae: [formula],
      style: { fill: { type: 'pattern' as const, pattern: 'solid' as const, bgColor: { argb: c } } }
    }))
  });

  // ---------------- 사용 안내
  const gs = wb.addWorksheet('사용 안내');
  gs.getColumn(1).width = 110;
  const guide = [
    `${kind.name} 당번표 사용 안내`,
    '',
    '■ 당번표 시트',
    ` · 이 파일에는 ${kind.name} 당번만 적습니다. 다른 지도는 각자의 당번표 엑셀에 있습니다.`,
    ' · 한 줄이 한 선생님의 당번입니다(날짜 · 요일 · 지도 · 자리 · 선생님 · 비고). 하루에 자리가 3개면 그날 줄이 3개입니다.',
    ' · 자리(인원과 이름, 위치)는 앱의 [지도 당번 › 당번 정하기] 위쪽 표에서 담당자가 정합니다. 자리 수가 바뀌어도 이 시트의 열은 그대로입니다.',
    ' · 당번은 앱에서 달별 표로 넣는 것이 가장 편합니다(순번대로 한 번에 채우기). 이 시트에서 직접 줄을 더하거나 고쳐도 됩니다.',
    ' · 지도 칸은 목록에서 고르고, 자리 칸은 앱에서 정한 자리 이름과 똑같이 적어 주세요.',
    ' · 오늘 줄은 노란색, 지난 날짜는 흐린 글씨로 보입니다. 필터로 날짜·지도·선생님별로 볼 수 있습니다.',
    ' · 인쇄·게시용 달별 표는 앱의 [당번표 › 인쇄용 엑셀]로 내려받으세요.',
    ' · 머리글(1행) 이름은 바꾸지 마세요. 앱이 머리글 이름으로 열을 찾습니다.',
    '',
    '■ 선생님 시트',
    ' · 당번표에서 고를 이름 목록입니다. 이메일이 있어야 앱이 채팅으로 알릴 수 있습니다.',
    ' · 오른쪽 횟수 열은 선생님별 당번 횟수를 자동으로 셉니다(골고루 나눴는지 확인).',
    '',
    '■ 변경 요청 시트',
    ' · 선생님이 앱에서 낸 변경 요청이 쌓입니다. 담당자가 앱에서 수락하면 당번표가 바뀌고, 거절하면 그대로입니다.',
    ' · 직접 고치지 말고 앱에서 처리해 주세요.'
  ];
  guide.forEach((t, i) => {
    const c = gs.getCell(i + 1, 1);
    c.value = t;
    if (i === 0) c.font = { bold: true, size: 14 };
    else if (t.indexOf('■') === 0) c.font = { bold: true };
  });

  const out = await wb.xlsx.writeBuffer();
  return toArrayBuffer(out as ArrayBuffer);
}

/**
 * 인쇄·게시용 달별 당번표: 한 줄 = 하루, 지도별 자리 열(자리 설명은 머리글 아래 작게).
 */
export async function buildMonthSheet(title: string, kinds: { kind: IDutyKind; slots: IDutySlot[] }[], days: IDutyDay[]): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('당번표');
  const total = 1 + kinds.reduce((n, k) => n + Math.max(1, k.slots.length), 0) + 1;
  ws.getColumn(1).width = 11;
  for (let c = 2; c < total; c++) ws.getColumn(c).width = 11;
  ws.getColumn(total).width = 16;
  ws.mergeCells(1, 1, 1, total);
  ws.getCell(1, 1).value = title;
  ws.getCell(1, 1).font = { bold: true, size: 15 };
  ws.getCell(1, 1).alignment = { horizontal: 'center' };
  ws.getRow(1).height = 28;
  const hasDesc = kinds.some((k) => k.slots.some((s) => !!s.desc));
  const headEnd = hasDesc ? 4 : 3;
  const box = { top: thin, left: thin, right: thin, bottom: thin };
  // 2행: 지도(병합), 3행: 자리, 4행: 자리 설명(있으면)
  ws.mergeCells(2, 1, headEnd, 1);
  ws.getCell(2, 1).value = '날짜';
  let c = 2;
  for (const k of kinds) {
    const n = Math.max(1, k.slots.length);
    if (n > 1) ws.mergeCells(2, c, 2, c + n - 1);
    ws.getCell(2, c).value = `${k.kind.icon} ${k.kind.name}`;
    for (let i = 0; i < n; i++) {
      const s = k.slots[i];
      ws.getCell(2, c + i).fill = fill(argb(k.kind.color));
      ws.getCell(2, c + i).font = { bold: true, color: { argb: 'FFFFFFFF' } };
      ws.getCell(3, c + i).value = s ? s.name : '';
      ws.getCell(3, c + i).fill = fill(soft(k.kind.color));
      ws.getCell(3, c + i).font = { bold: true };
      if (hasDesc) {
        ws.getCell(4, c + i).value = (s && s.desc) || '';
        ws.getCell(4, c + i).font = { size: 8, color: { argb: 'FF6B7280' } };
      }
    }
    c += n;
  }
  ws.mergeCells(2, total, headEnd, total);
  ws.getCell(2, total).value = '비고';
  for (let r = 2; r <= headEnd; r++)
    for (let x = 1; x <= total; x++) {
      const cell = ws.getCell(r, x);
      cell.border = box;
      cell.alignment = { horizontal: 'center', vertical: r === 4 ? 'top' : 'middle', wrapText: r === 4 };
      if (x === 1 || x === total) {
        cell.font = { bold: true };
        cell.fill = fill('FFE5E7EB');
      }
    }
  let r = headEnd + 1;
  for (const d of days) {
    const row = ws.getRow(r);
    const mon = dowOf(d.date) === '월';
    row.getCell(1).value = shortDay(d.date);
    row.getCell(1).font = { bold: true };
    let x = 2;
    for (const k of kinds) {
      const n = Math.max(1, k.slots.length);
      const e = entriesOf(d, k.kind, k.slots, true);
      for (let i = 0; i < n; i++) {
        const s = k.slots[i];
        const hit = s ? e.find((z) => z.slot === s.name) : undefined;
        row.getCell(x + i).value = hit ? hit.name : '';
      }
      x += n;
    }
    row.getCell(total).value = d.note;
    for (let y = 1; y <= total; y++) {
      const cell = row.getCell(y);
      cell.border = mon ? { ...box, top: { style: 'medium', color: { argb: 'FF6B7280' } } } : box;
      cell.alignment = { horizontal: y === total ? 'left' : 'center', vertical: 'middle' };
    }
    row.height = 22;
    r++;
  }
  ws.views = [{ state: 'frozen', ySplit: headEnd, xSplit: 1 }];
  ws.pageSetup = {
    paperSize: 9,
    orientation: total > 9 ? 'landscape' : 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    printTitlesRow: `2:${headEnd}`,
    horizontalCentered: true
  };
  const out = await wb.xlsx.writeBuffer();
  return toArrayBuffer(out as ArrayBuffer);
}

/**
 * 당번 정하기 '엑셀 입력 양식'(한 지도·한 달). 날짜 줄마다 자리 열에 이름을 적어 다시 올린다.
 * 지금 당번표에 적힌 이름은 미리 채워 두고(비었으면 빈 양식), 이름 칸은 숨은 '선생님' 시트 목록에서 고를 수 있다.
 */
export async function buildPlanSheet(o: {
  title: string;
  kind: IDutyKind;
  slots: IDutySlot[];
  dates: string[];
  value: (date: string, slot: string) => string;
  names: string[];
}): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.creator = '대진고 편의 기능';
  const ws = wb.addWorksheet('당번 입력');
  const list = wb.addWorksheet('선생님', { state: 'hidden' });
  [NO_DUTY, ...o.names].forEach((n, i) => (list.getCell(i + 1, 1).value = n));
  const last = 2 + o.slots.length + 1;
  ws.mergeCells(1, 1, 1, last);
  ws.getCell(1, 1).value = `${o.title} · 이름 칸만 채우고 앱의 '엑셀 올리기'로 올리세요 (날짜·머리글은 고치지 마세요, 쉬는 날은 비워 두기, 한 자리만 쉬면 '없음')`;
  ws.getCell(1, 1).font = { bold: true, size: 12 };
  ws.getCell(1, 1).alignment = { wrapText: true, vertical: 'middle' };
  ws.getRow(1).height = 36;
  const head = ['날짜', '요일', ...o.slots.map((s) => s.name), '비고'];
  head.forEach((h, i) => {
    const c = ws.getCell(2, i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: i >= 2 && i < last - 1 ? 'FFFFFFFF' : 'FF111827' } };
    c.fill = fill(i >= 2 && i < last - 1 ? argb(o.kind.color) : 'FFE5E7EB');
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = { top: thin, left: thin, right: thin, bottom: thin };
  });
  ws.getColumn(1).width = 13;
  ws.getColumn(2).width = 6;
  for (let i = 0; i < o.slots.length; i++) ws.getColumn(3 + i).width = Math.max(14, o.slots[i].name.length * 2 + 4);
  ws.getColumn(last).width = 20;
  const v = ws as unknown as Validations;
  o.dates.forEach((d, r) => {
    const row = ws.getRow(3 + r);
    row.getCell(1).value = d;
    row.getCell(2).value = dowOf(d);
    o.slots.forEach((s, i) => (row.getCell(3 + i).value = o.value(d, s.name) || null));
    for (let c = 1; c <= last; c++) {
      row.getCell(c).border = { top: dowOf(d) === '월' ? { style: 'medium', color: { argb: 'FF6B7280' } } : thin, left: thin, right: thin, bottom: thin };
      row.getCell(c).alignment = { horizontal: c === last ? 'left' : 'center', vertical: 'middle' };
      if (c <= 2) row.getCell(c).fill = fill('FFF3F4F6');
    }
  });
  if (o.slots.length && o.dates.length && o.names.length) {
    v.dataValidations.add(`${colName(2)}3:${colName(1 + o.slots.length)}${2 + o.dates.length}`, {
      type: 'list',
      allowBlank: true,
      formulae: [`선생님!$A$1:$A$${o.names.length + 1}`],
      showErrorMessage: true,
      errorStyle: 'warning',
      errorTitle: '선생님 명단에 없는 이름',
      error: '명단에 없는 이름입니다. 그래도 넣을까요?'
    });
  }
  ws.views = [{ state: 'frozen', ySplit: 2, xSplit: 2 }];
  const out = await wb.xlsx.writeBuffer();
  return toArrayBuffer(out as ArrayBuffer);
}

/** 올린 엑셀의 첫 시트(또는 '당번 입력' 시트)를 글자 표로 */
export async function readPlanRows(buf: ArrayBuffer): Promise<string[][]> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.getWorksheet('당번 입력') || wb.worksheets.find((w) => w.state !== 'hidden') || wb.worksheets[0];
  if (!ws) return [];
  const rows: string[][] = [];
  const width = Math.max(ws.columnCount, 1);
  for (let r = 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const out: string[] = [];
    for (let c = 1; c <= width; c++) out.push(cellText(row.getCell(c).value).trim());
    rows.push(out);
  }
  return rows;
}
