import type * as ExcelJSType from 'exceljs';
import { ICaDraft, ICaNumbered, SIDES, SIDE_NAME, byKey, classesOf, jobAlone, namesakes, numbered, oneClass, pairKey, pairsOf, report, scoreOf, sideOf, skipped } from './classAssign';
import { loadExcelJS } from './excelSplit';
import { toArrayBuffer } from './graph';

/**
 * 반 배정 엑셀: 전체 한 장('학생')과 반마다 한 장.
 * '학생' 시트는 관리의 '새 학년도 바꾸기'가 그대로 읽는 모양(구학번, 이름, 학년, 반, 번호)이다. 반마다 한 장인 시트는 거기서 학생 명단으로 읽히지 않게 머리글을 다르게 둔다.
 * 두 가지로 받는다. 나눠 줄 명단에는 분리한 학생과 반별 성적이 없다(다른 선생님께 드려도 갈등이 드러나지 않게).
 * 담당자용에는 '반별 성적'과 '분리한 학생' 시트가 더 있다(2026-12-28 선생님 말씀). 이 두 시트도 '새 학년도 바꾸기'에서 명단으로 읽히지 않는 머리글로 둔다.
 * 같은 반(3순위)과 따로 챙길 학생 표시는 어느 쪽에도 넣지 않는다.
 */
const LINE = { style: 'thin' as const, color: { argb: 'FFD4D8E5' } };
const EDGE: Partial<ExcelJSType.Borders> = { top: LINE, left: LINE, bottom: LINE, right: LINE };
/** 글꼴 이름을 함께 적어야 굵은 글씨만 다른 글꼴로 바뀌지 않는다 */
const BOLD: Partial<ExcelJSType.Font> = { name: 'Calibri', family: 2, size: 11, bold: true };
/** 칸 폭으로 센 글 길이(한글은 두 칸) */
const wide = (t: string): number => t.length + (t.match(/[^\x20-\x7e]/g) || []).length;
const MID: Partial<ExcelJSType.Alignment> = { horizontal: 'center', vertical: 'middle' };

export interface ICaBookOpts {
  /** 성적도 넣기(처음에는 꺼짐) */
  scores?: boolean;
  /** 담당자용: 반별 평균·최고점·최저점과 분리한 학생도 넣기 */
  full?: boolean;
}
type Cell = string | number;
const paint = (s: ExcelJSType.Worksheet, head: number, widths: number[]): void => {
  widths.forEach((w, i) => (s.getColumn(i + 1).width = w));
  s.eachRow((r, i) => {
    if (i < head) return;
    r.eachCell({ includeEmpty: true }, (c) => {
      c.border = EDGE;
      c.alignment = MID;
      if (i === head) {
        c.font = BOLD;
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF0FC' } };
      }
    });
  });
};

/** '반별 성적'에 넣을 점수가 하나라도 있는지 */
export const hasScores = (d: ICaDraft): boolean => !d.wiped && !!d.col && d.list.some((x) => scoreOf(d, x) !== undefined);

export interface ICaApartRow {
  kind: '1순위 반드시 분리' | '2순위 되도록 분리' | '이름이 같은 학생';
  side: string;
  /** 이름(구학번) 새 반 */
  who: string;
  ok: boolean;
  /** 모두 다른 반, 아니면 같은 반이 된 학생 */
  result: string;
  why: string;
}
/**
 * 분리한 묶음마다 누가 몇 반이 되었고 지켰는지.
 * 같은 반(3순위)이나 따로 챙길 학생으로 묶은 것이 글이나 빠진 까닭으로 드러나지 않게, 화면의 까닭(report)을 옮기지 않고 여기서 따로 적는다.
 */
export function apartRows(d: ICaDraft): ICaApartRow[] {
  const at = d.at || {};
  const m = byKey(d);
  const who = (k: string): string => {
    const no = m[k].id || m[k].exam;
    return `${m[k].name}${no ? `(${no})` : ''}`;
  };
  const free = skipped(d).map(([a, b]) => pairKey(a, b));
  const row = (kind: ICaApartRow['kind'], all: string[], why: (over: boolean) => string): ICaApartRow | undefined => {
    const ks = all.filter((k) => m[k] && at[k] !== undefined);
    if (ks.length < 2) return undefined;
    const by: { [c: number]: string[] } = {};
    ks.forEach((k) => (by[at[k]] = (by[at[k]] || []).concat(k)));
    const bad = Object.keys(by)
      .map(Number)
      .filter((c) => by[c].length > 1);
    // 쪽마다 반 수보다 많으면 모두 나눌 수 없다
    const over = SIDES.some((s) => ks.filter((k) => m[k].side === s).length > classesOf(d, s).length);
    return {
      kind,
      side: SIDES.filter((s) => ks.some((k) => m[k].side === s))
        .map((s) => SIDE_NAME[s])
        .join(', '),
      who: ks.map((k) => `${who(k)} ${at[k]}반`).join(', '),
      ok: !bad.length,
      result: bad.length ? bad.map((c) => `같은 ${c}반: ${by[c].map(who).join(', ')}`).join(' / ') : '모두 다른 반',
      why: !bad.length
        ? ''
        : kind === '1순위 반드시 분리' && bad.every((c) => pairsOf([by[c]]).every(([a, b]) => free.indexOf(pairKey(a, b)) >= 0))
        ? '1순위를 모두 지킬 수 없어 담당자가 예외로 고른 학생입니다.'
        : bad.every((c) => oneClass(d, m[by[c][0]].side!))
        ? `${SIDE_NAME[m[by[bad[0]][0]].side!]}은 한 반이라 분리할 수 없습니다.`
        : why(over)
    };
  };
  return d.groups[1]
    .map((g) => row('1순위 반드시 분리', g, () => '다시 나눠 주세요.'))
    .concat(
      d.groups[2].map((g) => row('2순위 되도록 분리', g, (over) => (over ? '한 묶음의 학생이 반 수보다 많아 모두 분리할 수는 없습니다.' : '다른 조건과 성적을 함께 맞추거나 손으로 옮기면서 같은 반이 되었습니다.'))),
      namesakes(d).map((x) => {
        // 일부러 같은 반에 둔 학생은 넣지 않는다. 그 학생과 같은 반이 된 학생이 있으면 '모두 다른 반'이 사실과 달라지니 줄을 빼고 화면에서만 알린다
        const kept = x.ks.filter((k) => x.together.some((p) => p.indexOf(k) >= 0));
        const rest = x.ks.filter((k) => kept.indexOf(k) < 0);
        if (rest.some((k) => kept.some((o) => at[o] !== undefined && at[o] === at[k]))) return undefined;
        return row('이름이 같은 학생', rest, (over) => (over ? '이름이 같은 학생이 반 수보다 많아 모두 분리할 수는 없습니다.' : '다른 조건과 함께 맞추지 못했거나, 이름을 보지 않고 나눈 결과입니다.'));
      })
    )
    .filter((x): x is ICaApartRow => !!x);
}
const round2 = (x: number): number => Math.round(x * 100) / 100;
/** 반별 인원과 평균·최고점·최저점, 쪽마다 전체와 반 평균 차이 */
function scoreRows(d: ICaDraft): Cell[][] {
  const r = report(d, d.at || {});
  const cell = (x: number | undefined): Cell => (x === undefined ? '' : round2(x));
  return SIDES.reduce((out: Cell[][], s) => {
    const l = r.rows.filter((x) => x.side === s);
    if (!l.length) return out;
    const v = sideOf(d, s)
      .map((x) => scoreOf(d, x))
      .filter((x): x is number => x !== undefined);
    const means = l.filter((x) => x.mean !== undefined).map((x) => round2(x.mean!));
    const [top, end] = v.length ? (d.low ? [Math.min(...v), Math.max(...v)] : [Math.max(...v), Math.min(...v)]) : [undefined, undefined];
    return out.concat(
      l.map((x): Cell[] => [SIDE_NAME[s], `${x.c}반`, x.n, cell(x.mean), cell(x.best), cell(x.worst)]),
      // 한 반뿐인 직업반은 전체와 차이가 따로 없다
      jobAlone(d, s) ? [] : [[SIDE_NAME[s], '전체', sideOf(d, s).length, cell(v.length ? v.reduce((a, b) => a + b, 0) / v.length : undefined), cell(top), cell(end)]],
      // 위에 적힌 평균끼리의 차이와 어긋나 보이지 않게, 적은 값으로 센다
      r.gap[s] === undefined ? [] : [[SIDE_NAME[s], '반 평균 차이', '', round2(Math.max(...means) - Math.min(...means)), '', '']]
    );
  }, []);
}

/** 한 학년이나, 확정한 여러 학년을 한 엑셀로(학년이 다르면 '학생' 시트에 이어 붙임) */
export async function buildCaBook(l: ICaDraft[], opts: ICaBookOpts = {}): Promise<ArrayBuffer> {
  const ExcelJS = await loadExcelJS();
  const wb = new ExcelJS.Workbook();
  const all = l
    .slice()
    .sort((a, b) => a.grade - b.grade)
    .map((d) => ({ d, rows: numbered(d, d.at || {}) }));
  const exam = all.some((x) => x.d.grade === 1);
  const scored = !!opts.scores && all.some((x) => !!x.d.col);
  const score = (d: ICaDraft, x: ICaNumbered): Cell => {
    const v = scoreOf(d, x.s);
    return v === undefined ? '' : v;
  };
  const s = wb.addWorksheet('학생', { views: [{ state: 'frozen', ySplit: 1 }] });
  s.addRow((['구학번', '이름', '신학번', '학년', '반', '번호'] as Cell[]).concat(exam ? ['수험 번호'] : [], scored ? ['점수'] : []));
  all.forEach(({ d, rows }) =>
    rows.forEach((x) => s.addRow(([x.s.id || '', x.s.name, x.id, d.grade, x.c, x.num] as Cell[]).concat(exam ? [d.grade === 1 ? x.s.exam || '' : ''] : [], scored ? [score(d, x)] : [])))
  );
  // 학번과 수험 번호는 글자로(0147의 0이 사라지지 않게)
  [1, 3].concat(exam ? [7] : []).forEach((c) => (s.getColumn(c).numFmt = '@'));
  paint(s, 1, [10, 12, 10, 7, 7, 7].concat(exam ? [12] : [], scored ? [9] : []));
  s.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 6 } };
  if (opts.full) {
    // 성적과 분리 목록을 지운 것은 넣을 것이 없다
    const kept = all.filter((x) => !x.d.wiped);
    const many = all.length > 1;
    const sideHead = all.some((x) => sideOf(x.d, 'j').length > 0) ? '일반·과중·직업반' : '일반반·과중반';
    const grade = (d: ICaDraft): Cell[] => (many ? [`새 ${d.grade}학년`] : []);
    const title = (w: ExcelJSType.Worksheet, t: string, n: number): void => {
      w.mergeCells(1, 1, 1, n);
      const c = w.getRow(1).getCell(1);
      c.value = t;
      c.font = { ...BOLD, size: 13 };
      c.alignment = { vertical: 'middle', wrapText: true };
      w.getRow(1).height = 24;
    };
    const low = kept.filter((x) => x.d.low && hasScores(x.d));
    if (kept.some((x) => hasScores(x.d))) {
      const head = (many ? ['학년'] : []).concat([sideHead, '새 반', '학생 수', '평균', '최고점', '최저점']);
      const w = wb.addWorksheet('반별 성적', { views: [{ state: 'frozen', ySplit: 2 }], pageSetup: { paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
      w.addRow([]);
      w.addRow(head);
      kept.filter((x) => hasScores(x.d)).forEach(({ d }) => scoreRows(d).forEach((x) => w.addRow(grade(d).concat(x))));
      paint(w, 2, (many ? [11] : []).concat([14, 14, 9, 10, 10, 10]));
      w.eachRow((r, i) => {
        if (i < 3) return;
        const n = many ? 1 : 0;
        r.getCell(4 + n).numFmt = '0.00';
        if (['전체', '반 평균 차이'].indexOf(String(r.getCell(2 + n).value)) >= 0)
          r.eachCell({ includeEmpty: true }, (c) => {
            c.font = BOLD;
            c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F9' } };
          });
      });
      title(w, `담당자용: 반별 성적${low.length ? ` (${many ? `새 ${low.map((x) => x.d.grade).join('·')}학년은 ` : ''}낮을수록 잘한 점수)` : ''}`, head.length);
    }
    if (kept.length) {
      const head = (many ? ['학년'] : []).concat(['구분', sideHead, '분리한 학생과 새 반', '결과', '못 지킨 까닭']);
      const w = wb.addWorksheet('분리한 학생', { views: [{ state: 'frozen', ySplit: 2 }], pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
      w.addRow([]);
      w.addRow(head);
      const good: boolean[] = [];
      kept.forEach(({ d }) =>
        apartRows(d).forEach((x) => {
          good.push(x.ok);
          w.addRow(grade(d).concat([x.kind, x.side, x.who, x.result, x.why]));
        })
      );
      if (!good.length) w.addRow((many ? [''] : []).concat(['분리한 학생이 없습니다.']));
      const widths = (many ? [11] : []).concat([20, 14, 62, 34, 44]);
      paint(w, 2, widths);
      const n = many ? 1 : 0;
      good.forEach((ok, i) => {
        const r = w.getRow(i + 3);
        let lines = 1;
        [3, 4, 5].forEach((c) => {
          const x = r.getCell(c + n);
          x.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
          lines = Math.max(lines, Math.ceil((wide(String(x.value || '')) * 1.1) / widths[c + n - 1]));
        });
        r.height = Math.min(400, 6 + lines * 15);
        r.getCell(4 + n).font = { ...BOLD, color: { argb: ok ? 'FF0E7A3D' : 'FFB3263E' } };
      });
      title(w, '담당자용: 분리한 학생이 들어 있으니 다른 선생님께 나눠 주지 마세요.', head.length);
    }
  }
  all.forEach(({ d, rows }) =>
    SIDES.forEach((side) =>
      classesOf(d, side).forEach((c) => {
        const mine = rows.filter((x) => x.c === c && x.s.side === side);
        if (!mine.length) return;
        const w = wb.addWorksheet(all.length > 1 ? `${d.grade}-${c}반` : `${c}반`, { views: [{ state: 'frozen', ySplit: 2 }], pageSetup: { paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 } });
        const head = ['새 번호', '성명', '신학번', d.grade === 1 ? '수험 번호' : '구학번'].concat(scored ? ['점수'] : []);
        w.addRow([`${d.year}학년도 ${d.grade}학년 ${c}반 (${SIDE_NAME[side]}, ${mine.length}명)`]);
        w.addRow(head);
        mine.forEach((x) => w.addRow(([x.num, x.s.name, x.id, (d.grade === 1 ? x.s.exam : x.s.id) || ''] as Cell[]).concat(scored ? [score(d, x)] : [])));
        w.getColumn(3).numFmt = '@';
        w.getColumn(4).numFmt = '@';
        paint(w, 2, [9, 14, 12, 12].concat(scored ? [9] : []));
        w.mergeCells(1, 1, 1, head.length);
        w.getRow(1).getCell(1).font = { ...BOLD, size: 14 };
      })
    )
  );
  return toArrayBuffer((await wb.xlsx.writeBuffer()) as ArrayBuffer);
}
export const bookName = (l: ICaDraft[], full = false): string => `${l[0].year}학년도 ${l.map((d) => d.grade).sort().join('·')}학년 새 반 명단${full ? '(담당자용)' : ''}.xlsx`;
