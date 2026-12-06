import type * as ExcelJSType from 'exceljs';
import { toArrayBuffer } from './graph';
import { DUTY_KINDS, REQUEST_HEADERS, REQUEST_SHEET, ROSTER_SHEET, TEACHER_SHEET, IDutyTeacher, dowOf, weekdays } from './duty';
import { colName } from './enrollment';

let excelPromise: Promise<typeof ExcelJSType> | undefined;
function loadExcelJS(): Promise<typeof ExcelJSType> {
  if (!excelPromise) {
    excelPromise = import(/* webpackChunkName: 'exceljs' */ 'exceljs').then(
      (m) => ((m as unknown as { default?: typeof ExcelJSType }).default || m) as typeof ExcelJSType
    );
  }
  return excelPromise;
}

const ROWS = 2000;
const thin = { style: 'thin' as const, color: { argb: 'FFD0D5DD' } };
const fill = (argb: string): ExcelJSType.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });

/** 학년도(3월 시작) 기준으로 이번 달부터 다음 학년도 2월까지 */
export function defaultSpan(today: Date = new Date()): { from: string; to: string } {
  const y = today.getFullYear();
  const school = today.getMonth() + 1 >= 3 ? y : y - 1;
  const from = `${y}-${String(today.getMonth() + 1).padStart(2, '0')}-01`;
  const endYear = school + 2;
  const feb = new Date(endYear, 2, 0).getDate();
  return { from, to: `${endYear}-02-${feb}` };
}

/**
 * '지도 당번표.xlsx' 서식.
 *  - 당번표: 한 줄 = 하루. 평일 날짜를 미리 넣어 두고, 자리 칸은 '선생님' 시트 명단에서 고른다(명단 밖 이름도 경고 뒤 허용).
 *    오늘 줄은 노란색, 월요일마다 굵은 선으로 주를 나눈다.
 *  - 선생님: 이름·이메일 + 지도별 당번 횟수(수식, 공평하게 나눴는지 확인용)
 *  - 변경 요청: 앱이 쓰는 기록(상태별 색)
 *  - 사용 안내
 */
export async function buildDutyTemplate(teachers: IDutyTeacher[], span: { from: string; to: string } = defaultSpan()): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  wb.creator = '대진고 편의 기능';

  // ---------------- 당번표
  const ws = wb.addWorksheet(ROSTER_SHEET, { views: [{ state: 'frozen', xSplit: 2, ySplit: 1 }], properties: { defaultRowHeight: 20 } });
  const slots = ([] as { slot: string; color: string }[]).concat(...DUTY_KINDS.map((k) => k.slots.map((slot) => ({ slot, color: k.color }))));
  const head = ['날짜', '요일', ...slots.map((s) => s.slot), '비고'];
  ws.columns = head.map((h, i) => ({ header: h, key: `c${i}`, width: i === 0 ? 13 : i === 1 ? 6 : i === head.length - 1 ? 24 : 11 }));
  ws.getColumn(1).numFmt = 'yyyy-mm-dd';
  const hr = ws.getRow(1);
  hr.height = 24;
  hr.eachCell((c, i) => {
    const s = slots[i - 3];
    c.font = { bold: true, color: { argb: s ? 'FFFFFFFF' : 'FF1F2937' } };
    c.fill = fill(s ? `FF${s.color.slice(1).toUpperCase()}` : 'FFE5E7EB');
    c.alignment = { horizontal: 'center', vertical: 'middle' };
    c.border = { top: thin, left: thin, right: thin, bottom: thin };
  });
  const dates = weekdays(span.from, span.to);
  // 날짜가 정해진 공휴일은 비고에 적어 둔다(설·추석 등 음력 공휴일과 대체공휴일은 직접)
  const HOLIDAY: { [md: string]: string } = {
    '01-01': '신정',
    '03-01': '삼일절',
    '05-05': '어린이날',
    '06-06': '현충일',
    '08-15': '광복절',
    '10-03': '개천절',
    '10-09': '한글날',
    '12-25': '성탄절'
  };
  dates.forEach((d, i) => {
    const [y, m, day] = d.split('-').map(Number);
    const row = ws.getRow(i + 2);
    row.getCell(1).value = new Date(Date.UTC(y, m - 1, day));
    row.getCell(2).value = dowOf(d);
    row.getCell(2).alignment = { horizontal: 'center' };
    const h = HOLIDAY[d.slice(5)];
    if (h) {
      row.getCell(head.length).value = `공휴일(${h})`;
      row.getCell(head.length).font = { color: { argb: 'FFDC2626' } };
    }
    // 월요일 위에 굵은 선(주 구분)
    if (dowOf(d) === '월')
      for (let c = 1; c <= head.length; c++) row.getCell(c).border = { top: { style: 'medium', color: { argb: 'FF9CA3AF' } } };
  });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: head.length } };
  ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:1' };
  const lastCol = colName(head.length - 1);
  // 자리 칸: '선생님' 시트 명단에서 고르기(명단 밖 이름은 경고만)
  (ws as unknown as { dataValidations: { add: (address: string, v: ExcelJSType.DataValidation) => void } }).dataValidations.add(`C2:${colName(1 + slots.length)}${ROWS}`, {
    type: 'list',
    allowBlank: true,
    formulae: ['선생님명단'],
    showErrorMessage: true,
    errorStyle: 'warning',
    errorTitle: '명단에 없는 이름',
    error: "'선생님' 시트에 없는 이름입니다. 그래도 넣으려면 '예'를 누르세요."
  });
  ws.addConditionalFormatting({
    ref: `A2:${lastCol}${ROWS}`,
    rules: [
      {
        type: 'expression',
        priority: 1,
        formulae: ['$A2=TODAY()'],
        style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFF3C4' } }, font: { bold: true } }
      },
      {
        type: 'expression',
        priority: 2,
        formulae: ['AND($A2<>"",$A2<TODAY())'],
        style: { font: { color: { argb: 'FF9CA3AF' } } }
      }
    ]
  });

  // ---------------- 선생님
  const ts = wb.addWorksheet(TEACHER_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
  const sum = DUTY_KINDS.map((k) => {
    const first = 2 + slots.findIndex((s) => s.slot === k.slots[0]);
    return { name: k.short, range: `${ROSTER_SHEET}!$${colName(first)}:$${colName(first + k.slots.length - 1)}` };
  });
  ts.columns = [
    { header: '이름', key: 'name', width: 12 },
    { header: '이메일', key: 'email', width: 30 },
    ...sum.map((s, i) => ({ header: `${s.name} 횟수`, key: `k${i}`, width: 12 })),
    { header: '합계', key: 'total', width: 8 }
  ];
  ts.getRow(1).eachCell((c) => {
    c.font = { bold: true };
    c.fill = fill('FFE5E7EB');
    c.alignment = { horizontal: 'center' };
  });
  const sorted = teachers.slice().sort((a, b) => a.name.localeCompare(b.name, 'ko'));
  for (let r = 2; r <= 301; r++) {
    const t = sorted[r - 2];
    const row = ts.getRow(r);
    if (t) {
      row.getCell(1).value = t.name;
      row.getCell(2).value = t.email;
    }
    sum.forEach((s, i) => {
      row.getCell(3 + i).value = { formula: `IF($A${r}="","",COUNTIF(${s.range},$A${r}))`, date1904: false } as ExcelJSType.CellFormulaValue;
    });
    const a = colName(2);
    const z = colName(1 + sum.length);
    row.getCell(3 + sum.length).value = { formula: `IF($A${r}="","",SUM(${a}${r}:${z}${r}))`, date1904: false } as ExcelJSType.CellFormulaValue;
  }
  ts.getCell(`${colName(4 + sum.length)}1`).value = '※ 횟수는 당번표 전체 기간 기준입니다. 이름은 앱의 [당번 정하기 › 선생님 명단 새로 넣기]로 다시 채울 수 있습니다.';
  ts.getCell(`${colName(4 + sum.length)}1`).font = { color: { argb: 'FF6B7280' }, italic: true };
  // 고르기 목록: 이름이 있는 만큼만
  wb.definedNames.add(`'${TEACHER_SHEET}'!$A$2:$A$301`, '선생님명단');

  // ---------------- 변경 요청
  const rs = wb.addWorksheet(REQUEST_SHEET, { views: [{ state: 'frozen', ySplit: 1 }] });
  const widths: { [h: string]: number } = { 번호: 16, '요청 일시': 17, 지도: 13, 날짜: 12, 자리: 10, 사유: 30, 답변: 30, '처리 일시': 17, '요청 이메일': 26, '바꿀 이메일': 26 };
  rs.columns = REQUEST_HEADERS.map((h) => ({ header: h, key: h, width: widths[h] || 12 }));
  rs.getRow(1).eachCell((c) => {
    c.font = { bold: true };
    c.fill = fill('FFE5E7EB');
    c.alignment = { horizontal: 'center' };
  });
  rs.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: REQUEST_HEADERS.length } };
  const stCol = colName(REQUEST_HEADERS.indexOf('상태'));
  const rLast = colName(REQUEST_HEADERS.length - 1);
  const tone: [string, string][] = [
    ['대기', 'FFFFEDD5'],
    ['수락', 'FFDCFCE7'],
    ['거절', 'FFF3F4F6'],
    ['취소', 'FFF3F4F6']
  ];
  rs.addConditionalFormatting({
    ref: `A2:${rLast}${ROWS}`,
    rules: tone.map(([v, c], i) => ({
      type: 'expression' as const,
      priority: i + 1,
      formulae: [`$${stCol}2="${v}"`],
      style: { fill: { type: 'pattern' as const, pattern: 'solid' as const, bgColor: { argb: c } } }
    }))
  });

  // ---------------- 사용 안내
  const gs = wb.addWorksheet('사용 안내');
  gs.getColumn(1).width = 110;
  const guide = [
    '지도 당번표 사용 안내',
    '',
    '■ 당번표 시트',
    ' · 한 줄이 하루입니다. 평일 날짜가 미리 들어 있고, 자리 칸(경건반 1~3, 중식지도 1~2, 정문, 상생문)을 누르면 선생님 이름을 고를 수 있습니다.',
    ' · 쉬는 날은 자리를 비워 두고 비고에 적어 주세요(예: 개교기념일). 날짜 줄을 지워도 됩니다.',
    ' · 오늘 줄은 노란색, 지난 날짜는 흐린 글씨로 보입니다.',
    ' · 앱의 [지도 당번 › 당번 정하기]에서 순번대로 한 번에 채울 수도 있습니다.',
    ' · 머리글(1행) 이름은 바꾸지 마세요. 앱이 머리글 이름으로 자리를 찾습니다.',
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
