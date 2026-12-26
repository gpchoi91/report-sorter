// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/** 한 시트에 반별 표가 이어진 엑셀(R5F-1): 다른 반 자료가 첫 반 담임께 가지 않는지. 이름은 모두 지어낸 것 */
import type { Workbook, Worksheet } from 'exceljs';
import { IStudent, classifyPath, findClassOnly, findClasses } from './classify';
import { loadExcelJS } from './excelSplit';
import { IPlan, buildPlan, resplitExcel } from './processor';

const stu = (id: string, name: string): IStudent => ({ grade: +id[0], cls: +id.slice(1, 3), num: +id.slice(3), name });
const NAME: { [id: string]: string } = {
  '20101': '강이루', '20102': '고아람', '20103': '노을찬', '20104': '한겨울',
  '20201': '도담이', '20202': '라온별', '20203': '마루한', '20204': '한겨울',
  '20301': '바다솔', '20302': '사랑찬', '20303': '아라늘'
};
const ROSTER = Object.keys(NAME).map((id) => stu(id, NAME[id]));
const nm = (c: number, n: number): string => NAME[`20${c}0${n}`];
const N3 = [1, 2, 3];
type Row = (string | number)[];

async function plan(build: (wb: Workbook) => void, file = '활동 결과.xlsx'): Promise<IPlan> {
  const E = await loadExcelJS();
  const wb = new E.Workbook();
  build(wb);
  const u = new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer);
  const data = u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
  return buildPlan([{ name: file, size: data.byteLength, arrayBuffer: async () => data } as unknown as File], ROSTER);
}
const add = (wb: Workbook, rows: Row[], name = '전체'): Worksheet => {
  const ws = wb.addWorksheet(name);
  ws.addRows(rows);
  return ws;
};
const open = async (data: ArrayBuffer): Promise<Workbook> => {
  const E = await loadExcelJS();
  const wb = new E.Workbook();
  await wb.xlsx.load(data);
  return wb;
};
/** '2-1: 첫 줄 / 둘째 줄 …' 모양으로 나눈 결과(엑셀째 남은 것은 '통째로') */
async function parts(p: IPlan): Promise<string[]> {
  const out: string[] = [];
  for (const i of p.items) {
    let body = '통째로';
    if (i.reason === 'excel') {
      const lines: string[] = [];
      (await open(i.data)).worksheets.forEach((ws) => {
        for (let r = 1; r <= ws.rowCount; r++) {
          const cells: string[] = [];
          ws.getRow(r).eachCell({ includeEmpty: true }, (c) => cells.push(c.value === null || c.value === undefined ? '' : String(c.value)));
          lines.push(cells.join(','));
        }
      });
      body = lines.join(' / ');
    }
    out.push(`${i.grade || ''}-${i.cls || ''}: ${body}`);
  }
  return out;
}
/** 반마다 [제목 줄들, 머리글, 자료 3줄] */
const sections = (title: (c: number) => Row, head: Row | undefined, row: (c: number, n: number) => Row, classes = [1, 2]): Row[] =>
  ([] as Row[]).concat(...classes.map((c) => [title(c), ...(head ? [head] : []), ...N3.map((n) => row(c, n)), []]));

describe('한 시트에 반별 표가 아래로 이어진 엑셀(R5F-1)', () => {
  const score = (c: number, n: number): Row => [n, nm(c, n), c * 10 + n];
  const HEAD = ['번호', '이름', '점수'];
  const body = (c: number): string => N3.map((n) => score(c, n).join(',')).join(' / ');

  it("'2학년 1반'·'2학년 2반' 제목으로 나누고, 학생은 그 반 명단에서 찾는다(이름이 같은 다른 반 학생 포함)", async () => {
    const p = await plan((wb) => add(wb, sections((c) => [`2학년 ${c}반`], ['번호', '성 명'], (c, n) => [n + 1, nm(c, n + 1)])));
    expect(await parts(p)).toEqual([
      '2-1: 2학년 1반 / 번호,성 명 / 2,고아람 / 3,노을찬 / 4,한겨울',
      '2-2: 2학년 2반 / 번호,성 명 / 2,라온별 / 3,마루한 / 4,한겨울'
    ]);
    expect(p.items.map((i) => i.students.map((s) => `${s.cls}-${s.num}`).join(' '))).toEqual(['1-2 1-3 1-4', '2-2 2-3 2-4']);
    expect(p.excels[0].analysis.sheets[0].unassignedRows).toEqual([]);
  });

  it.each<[string, (c: number) => Row]>([
    ['긴 제목', (c) => [`2026학년도 2학년 ${c}반 독서 활동 명단`]],
    ['인원이 붙은 제목', (c) => [`2학년 ${c}반 25명`]],
    ['2-1반', (c) => [`2-${c}반`]],
    ['201반', (c) => [`20${c}반`]],
    ['학년을 줄인 둘째 제목', (c) => [c === 1 ? '2학년 1반' : `${c}반`]],
    ['제목 옆 담임 칸', (c) => [`2학년 ${c}반`, '', '담임 가나다']],
    ['학급 칸', (c) => ['학급', `2학년 ${c}반`]]
  ])('제목 모양: %s', async (_n, title) => {
    const got = await parts(await plan((wb) => add(wb, sections(title, HEAD, score))));
    expect(got).toEqual([1, 2].map((c) => `2-${c}: ${title(c).join(',')} / 번호,이름,점수 / ${body(c)}`));
  });

  it('모두의 제목·머리글은 반마다 넣고, 머리글이 첫 반에만 있어도 다른 반에 넣는다. 40줄 뒤의 반도 나눈다', async () => {
    expect(await parts(await plan((wb) => add(wb, [['2학년 1반~3반 결과'], HEAD, ...sections((c) => [`2학년 ${c}반`], undefined, score, [1, 2, 3])])))).toEqual(
      [1, 2, 3].map((c) => `2-${c}: 2학년 1반~3반 결과 / 번호,이름,점수 / 2학년 ${c}반 / ${body(c)}`)
    );
    const once = await plan((wb) => add(wb, [['2학년 1반'], HEAD, ...N3.map((n) => score(1, n)), [], ['2학년 2반'], ...N3.map((n) => score(2, n))]));
    expect((await parts(once))[1]).toBe(`2-2: 2학년 2반 / 번호,이름,점수 / ${body(2)}`);
    const far = await plan((wb) => add(wb, [['2학년 1반'], HEAD, ...Array.from({ length: 45 }, (_, i) => [i + 1, nm(1, (i % 4) + 1), 1]), ['2학년 2반'], HEAD, [1, '도담이', 2]]));
    expect((await parts(far))[1]).toBe('2-2: 2학년 2반 / 번호,이름,점수 / 1,도담이,2');
  });

  it('서식·병합·줄 높이·칸 너비를 지키고 수식은 값으로 옮긴다', async () => {
    const p = await plan((wb) => {
      const ws = add(wb, sections((c) => [`2학년 ${c}반`, '', ''], ['번호', '모둠', '점수', '이름'], (c, n) => [n, n === 1 ? '가' : '', c * 10 + n, nm(c, n)]));
      [1, 7].forEach((r) => {
        ws.mergeCells(`A${r}:C${r}`);
        ws.mergeCells(`B${r + 2}:B${r + 4}`);
        ws.getCell(`A${r}`).font = { bold: true, size: 14 };
        ws.getRow(r).height = 30;
        ws.getCell(`C${r + 4}`).value = { formula: `C${r + 3}+1`, result: 99 } as never;
        ws.getCell(`C${r + 4}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
      });
      ws.getColumn(2).width = 22;
    });
    expect(p.items).toHaveLength(2);
    for (const i of p.items) {
      const ws = (await open(i.data)).worksheets[0];
      expect((ws.model as unknown as { merges: string[] }).merges.sort()).toEqual(['A1:C1', 'B3:B5']);
      expect(ws.getCell('A1').value).toBe(`2학년 ${i.cls}반`);
      expect(ws.getCell('A1').font).toMatchObject({ bold: true, size: 14 });
      expect(ws.getRow(1).height).toBe(30);
      expect(ws.getColumn(2).width).toBe(22);
      expect(ws.getCell('C5').value).toBe(99);
      expect(ws.getCell('C5').fill).toMatchObject({ fgColor: { argb: 'FFFFFF00' } });
    }
  });

  it('학급 열에만 반이 적힌 표도 반별로 나눈다(세로 병합 포함)', async () => {
    const p = await plan((wb) => {
      const ws = add(wb, [['학급', '번호', '이름', '점수'], ...[1, 2].map((c) => N3.map((n) => [n === 1 ? `2학년 ${c}반` : '', n, nm(c, n), c * 10 + n])).reduce((a, b) => a.concat(b))]);
      ws.mergeCells('A2:A4');
      ws.mergeCells('A5:A7');
    });
    expect(await parts(p)).toEqual([1, 2].map((c) => `2-${c}: 학급,번호,이름,점수 / ${N3.map((n) => `2학년 ${c}반,${n},${nm(c, n)},${c * 10 + n}`).join(' / ')}`));
  });

  it('제목의 반과 다른 반 학생이 적힌 줄은 빼고 알린다', async () => {
    const p = await plan((wb) => add(wb, [['2학년 1반'], ['번호', '이름'], [1, '강이루'], [2, '고아람'], [], ['2학년 2반'], ['번호', '이름'], [1, '도담이'], [2, '라온별'], [3, '노을찬']]));
    expect(await parts(p)).toEqual(['2-1: 2학년 1반 / 번호,이름 / 1,강이루 / 2,고아람', '2-2: 2학년 2반 / 번호,이름 / 1,도담이 / 2,라온별']);
    expect(p.excels[0].analysis.sheets[0].unassignedRows).toEqual([10]);
  });
});

describe('여러 반이 섞였는데 확실히 나누지 못하면 보내지 않고 까닭을 알린다(R5F-1)', () => {
  const SIDE = [['2학년 1반', '', '2학년 2반'], ['번호', '이름', '번호', '이름'], ...N3.map((n) => [n, nm(1, n), n, nm(2, n)])];
  it.each<[string, Row[], RegExp]>([
    ['옆으로 나란한 표', SIDE, /옆으로 나란히/],
    ['옆으로 나란한 표(1반·2반)', [['1반', '', '2반'], ...SIDE.slice(1)], /옆으로 나란히/],
    ['옆으로 나란한 표(제목 없음)', SIDE.slice(1), /옆으로 나란히/],
    ['여러 반 제목 한 줄', [['2학년 1반, 2반 독서'], ['번호', '점수'], [1, 80], [2, 90]], /2학년 1반, 2학년 2반/],
    ['2학년 1-3반', [['2학년 1-3반 독서'], ['번호', '점수'], [1, 80], [2, 90]], /2학년 1반, 2학년 3반/],
    ['제목이 표 아래', [['번호', '점수'], [1, 80], ['2학년 1반'], ['번호', '점수'], [1, 90], ['2학년 2반']], /한 시트에 있어/],
    ['반 제목 없는 표가 더 있음', [['2학년 1반'], ['번호', '점수'], [1, 80], [], ['2학년 2반'], ['번호', '점수'], [1, 90], [], ['번호', '점수'], [1, 70]], /한 시트에 있어/],
    ['글 속에만 여러 반', [['순서', '한 일'], ['가', '2학년 1반 체육대회 진행함'], ['나', '2학년 2반 응원함']], /여러 반/]
  ])('%s', async (_n, rows, why) => {
    const p = await plan((wb) => add(wb, rows));
    expect(await parts(p)).toEqual(['-: 통째로']);
    expect(p.excels[0].analysis.sheets[0].mode).toBe('unknown');
    expect(p.excels[0].analysis.sheets[0].why).toMatch(why);
  });

  it('파일 이름에 한 반이 적혀 있어도 여러 반 표가 섞였으면 통째로 보내지 않는다', async () => {
    const p = await plan((wb) => add(wb, SIDE), '2학년 1반 독서.xlsx');
    expect(p.items.map((i) => [i.grade, i.cls, i.reason])).toEqual([[undefined, undefined, 'ambiguous']]);
  });

  it('까닭을 본 뒤 이름 열을 고르면 그 열대로 나눈다', async () => {
    const p = await plan((wb) => add(wb, [['2학년 1반, 2반 독서'], ['번호', '별명'], [1, '강이루'], [2, '도담이'], [3, '고아람']]));
    expect(p.items[0].grade).toBeUndefined();
    const s = p.excels[0].analysis.sheets[0];
    expect(s.columns.map((c) => c.title)).toEqual(['번호', '별명']);
    const again = await resplitExcel(p, p.excels[0].key, s.name, 2, ROSTER);
    expect((await parts(again)).map((x) => x.slice(0, 3))).toEqual(['2-1', '2-2']);
  });

  it('파일·압축 파일 이름에 여러 반이 적혀 있으면 첫 반으로 정하지 않는다', () => {
    expect(classifyPath('2학년 1반~3반 독서.hwp', []).reason).toBe('ambiguous');
    expect(classifyPath('2학년 1반, 2반 합동.hwp', []).reason).toBe('ambiguous');
    expect(classifyPath('2학년 1-3반 독서.hwp', []).grade).toBeUndefined();
    // 폴더의 반이 먼저, '2-3반'·'104반'·'3반 2조'는 예전처럼
    expect(classifyPath('2학년 1반/2학년 3반과 토론.hwp', [])).toMatchObject({ grade: 2, cls: 1, reason: 'class' });
    expect(classifyPath('2학년 2-3반 독서.hwp', [])).toMatchObject({ grade: 2, cls: 3, reason: 'class' });
    expect(classifyPath('104반 3반장 안내.hwp', [])).toMatchObject({ grade: 1, cls: 4, reason: 'class' });
    expect(findClassOnly('2학년 3반 2조')).toEqual({ grade: 2, cls: 3 });
    expect(findClasses('1학년 10반, 11반 / 1-2반')).toEqual([{ grade: 1, cls: 10 }, { grade: 1, cls: 11 }, { grade: 1, cls: 2 }]);
  });
});

describe('지금 잘 나뉘는 엑셀은 그대로(R5F-1, 고치기 전 코드로 돌린 결과와 같음)', () => {
  it.each<[string, (wb: Workbook) => void, string[]]>([
    [
      '한 반 표(짧은 제목, 합계 줄까지 시트째)',
      (wb) => add(wb, [['2학년 1반'], ['번호', '이름'], [1, '강이루'], [2, '고아람'], ['합계', '2명']]),
      ['2-1: 2학년 1반 / 번호,이름 / 1,강이루 / 2,고아람 / 합계,2명']
    ],
    [
      '한 반 표의 글에 다른 반이 나옴',
      (wb) => add(wb, [['2학년 1반'], ['번호', '소감'], [1, '2학년 3반과 토론함'], [], ['2학년 3반과 함께 활동하였습니다.'], ['※ 2학년 2반은 다음 주에 냅니다']]),
      ['2-1: 2학년 1반 / 번호,소감 / 1,2학년 3반과 토론함 /  / 2학년 3반과 함께 활동하였습니다. / ※ 2학년 2반은 다음 주에 냅니다']
    ],
    [
      '상대 반이 적힌 표',
      (wb) => add(wb, [['2학년 1반 농구 결과'], ['순서', '상대', '점수'], [1, '2학년 2반', '3:2'], [2, '2학년 3반', '1:0']]),
      ['2-1: 2학년 1반 농구 결과 / 순서,상대,점수 / 1,2학년 2반,3:2 / 2,2학년 3반,1:0']
    ],
    [
      '시트마다 한 반',
      (wb) => [1, 2].forEach((c) => add(wb, [['번호', '점수'], [1, c]], `2-${c}반`)),
      ['2-1: 번호,점수 / 1,1', '2-2: 번호,점수 / 1,2']
    ],
    [
      '여러 반 학번이 섞인 표와 위쪽 반별 통계',
      (wb) => add(wb, [['학급', '2학년 1반', '2학년 2반'], ['인원', 1, 1], [], ['학번', '이름'], [20101, '강이루'], [20201, '도담이']]),
      ['2-1: 학급,2학년 1반,2학년 2반 / 20101,강이루', '2-2: 학급,2학년 1반,2학년 2반 / 20201,도담이']
    ],
    [
      '멘토·멘티 표',
      (wb) => add(wb, [['멘토', '', '멘티'], ['학번', '이름', '학번', '이름'], [20101, '강이루', 20201, '도담이'], [20102, '고아람', 20202, '라온별']]),
      ['2-1: 멘토,,멘티 / 학번,이름,학번,이름 / 20101,강이루,20201,도담이 / 20102,고아람,20202,라온별']
    ]
  ])('%s', async (_n, build, want) => {
    expect(await parts(await plan(build))).toEqual(want);
  });
});

const ids = (p: IPlan): string[] => p.items.map((i) => `${i.grade || ''}-${i.cls || ''} ${i.students.map((s) => s.num).join(' ')}`);
const SCORE = (c: number, n: number): Row => [n, c * 10 + n];

describe('번호가 순번인 명단은 이름으로 학생을 정한다(R6A-1)', () => {
  // 실제 번호는 4번·2번인데 번호 칸은 1, 2
  const serial = (c: number): Row[] => [[1, nm(c, 4), '글짓기'], [2, nm(c, 2), '그림']];
  it.each(['학생명', '학생', '참가자', '대표 학생', '이름'])('머리글 %s: 반 제목 아래 / 학급 열', async (head) => {
    const under = await plan((wb) => add(wb, [1, 2].map((c): Row[] => [[`2학년 ${c}반`], ['번호', head, '종목'], ...serial(c), []]).reduce((a, b) => a.concat(b))));
    expect(ids(under)).toEqual(['2-1 4 2', '2-2 4 2']);
    const col = await plan((wb) => add(wb, [['참가 명단'], ['번호', '학급', head], [1, '2학년 1반', nm(1, 3)], [2, '2학년 1반', nm(1, 2)], [3, '2학년 2반', nm(2, 1)], [4, '2학년 2반', nm(2, 3)]]));
    expect(ids(col)).toEqual(['2-1 3 2', '2-2 1 3']);
  });

  it('명단에 없는 이름은 번호로 학생을 정하지 않고 알린다', async () => {
    const p = await plan((wb) => add(wb, sections((c) => [`2학년 ${c}반`], ['번호', '학생명'], (c, n) => [n, n === 1 ? '없는이' : nm(c, n)])));
    expect(ids(p)).toEqual(['2-1 2 3', '2-2 2 3']);
    expect(p.warnings!.join()).toMatch(/3, 9행은 적힌 이름을 그 반 명단에서 찾지 못해/);
  });

  it('짝·추천한 친구 칸은 그 줄 학생의 이름으로 보지 않는다', async () => {
    const p = await plan((wb) => add(wb, sections((c) => [`2학년 ${c}반`], ['번호', '추천 친구'], (c, n) => [n, nm(c, (n % 3) + 1)])));
    expect(ids(p)).toEqual(['- ']);
  });

  it.each<[string, Row[]]>([
    ['반 제목 아래 번호·점수', sections((c) => [`2학년 ${c}반`], ['번호', '점수'], SCORE)],
    ['명단에 없는 이름뿐', sections((c) => [`2학년 ${c}반`], ['번호', '대표자'], (_c, n) => [n, `모르는${n}`])],
    ['반 대항 결과(번호·학급·점수)', [['반 대항전'], ['번호', '학급', '점수'], ...N3.map((c) => [c, `2학년 ${c}반`, c * 10])]]
  ])('이름으로 확인하지 못하면 나누지도 학생을 적지도 않고 까닭을 알린다: %s', async (_n, rows) => {
    const p = await plan((wb) => add(wb, rows));
    expect(ids(p)).toEqual(['- ']);
    expect(p.excels[0].analysis.sheets[0].why).toMatch(/학생 명단에서 확인하지 못해.*한 반 자료면 아래에서 반을 골라/);
    // 파일 이름에 한 반이 적혀 있어도, 번호가 이어진 반별 명단 모양이면 통째로 보내지 않는다
    if (/번호·점수/.test(_n)) expect(ids(await plan((wb) => add(wb, rows), '2학년 1반.xlsx'))).toEqual(['- ']);
  });
});

describe('다른 반을 다룬 한 반의 자료는 쪼개지 않는다(R6A-2)', () => {
  const survey = (c: number): Row[] => [[`2학년 ${c}반 설문 결과`], ['만족 10명, 불만족 5명']];
  const table = (c: number): Row[] => [[`2학년 ${c}반 결과`], ['번호', '응답', '인원'], [1, '만족', 10], [2, '불만족', 5], []];
  const G = '2학년 1반 3모둠 보고서.xlsx';
  it.each<[string, Row[], string, string]>([
    ['반별 설문(한 칸 줄)', [['3모둠 탐구 보고서'], ...survey(1), ...survey(3)], G, 'Sheet1'],
    ['반별 설문 표', [['2학년 1반 3모둠 탐구 보고서'], ['주제', '급식'], ...table(3), ...table(2)], G, 'Sheet1'],
    ['반별 비교표(번호·반)', [['번호', '반', '만족'], ...N3.map((c) => [c, `2학년 ${c}반`, c])], G, 'Sheet1'],
    ['반별 비교 가로표', [['', '2학년 1반', '2학년 2반'], ['만족', 10, 12]], G, 'Sheet1'],
    ['시트 이름이 한 반', [['3모둠 탐구'], ['반', '만족'], ['2학년 1반', 10], ['2학년 2반', 3]], '탐구.xlsx', '2학년 1반'],
    ['시트 이름이 1반', [['3모둠 탐구'], ['반', '만족'], ['2학년 1반', 10], ['2학년 2반', 3]], '탐구.xlsx', '1반'],
    ['제목: 다른 반과 합동', [['2학년 1반 (2학년 3반과 합동)'], ['번호', '소감'], ...N3.map((n) => [n, '좋음'])], '합동.xlsx', 'Sheet1'],
    ['협력 학급 칸', [['활동 결과 보고서'], ['협력 학급', '2학년 2반'], ['대상', '2학년 1반'], ['번호', '이름'], ...N3.map((n) => [n, nm(1, n)])], '활동.xlsx', 'Sheet1'],
    ['제목 아래 비교 가로표', [['2학년 1반 3모둠 탐구 보고서'], ['', '2학년 1반', '2학년 2반'], ['만족', 10, 12]], '탐구.xlsx', 'Sheet1'],
    ['경기 결과', [['2학년 1반 체육대회 결과'], ['예선: 2학년 3반 승'], ['결승: 2학년 2반 패']], '체육대회.xlsx', 'Sheet1'],
    ['점수표 아래 비교 줄', [['2학년 1반'], ['번호', '점수'], ...N3.map((n) => [n, 80]), ['2학년 2반', 78], ['2학년 3반', 79]], '결과.xlsx', 'Sheet1'],
    ['모둠 보고서 안의 다른 반 결과', [['2학년 1반 3모둠 탐구 보고서'], ['주제', '급식'], ...table(2), ...table(3)], '탐구.xlsx', 'Sheet1'],
    ['개인 보고서', [['2학년 1반', '3번', '노을찬'], ['2학년 2반 결과'], ['응답', '인원'], ['좋음', 3], ['2학년 3반 결과'], ['응답', '인원'], ['좋음', 4]], '탐구.xlsx', 'Sheet1'],
    ['파일 이름은 한 반, 글 속에만 다른 반', [['번호', '소감'], [1, '2학년 3반과 함께'], [2, '좋았다']], '2학년 1반 소감.xlsx', 'Sheet1'],
    ['명단 칸에 다른 반 이야기', [['학생명', '소감'], ['강이루', '2학년 3반과 함께'], ['고아람', '좋았다']], '소감.xlsx', 'Sheet1']
  ])('%s', async (_n, rows, file, sheet) => {
    const p = await plan((wb) => add(wb, rows, sheet), file);
    expect(p.items.map((i) => [i.grade, i.cls])).toEqual([[2, 1]]);
    // 줄이 하나도 빠지지 않는다
    expect((await parts(p))[0].split(' / ').filter((x) => x.trim())).toHaveLength(rows.filter((r) => r.length).length);
  });

  it('한 반 명단 옆의 반별 통계 시트는 그 반 파일에 함께 둔다', async () => {
    const p = await plan((wb) => {
      add(wb, [['2학년 1반'], ['번호', '이름'], ...N3.map((n) => [n, nm(1, n)])], '2-1반');
      add(wb, [['반', '참여'], ['2학년 1반', 3], ['2학년 2반', 2]], '통계');
    });
    expect(p.items.map((i) => [i.grade, i.cls])).toEqual([[2, 1]]);
    expect((await open(p.items[0].data)).worksheets.map((w) => w.name)).toEqual(['2-1반', '통계']);
  });

  it('여러 반 명단 옆의 반별 통계 시트는 어느 반에도 넣지 않고 빠졌다고 알린다', async () => {
    const p = await plan((wb) => {
      [1, 2].forEach((c) => add(wb, [['번호', '이름'], ...N3.map((n) => [n, nm(c, n)])], `2-${c}반`));
      add(wb, [['반', '참여'], ['2학년 1반', 3], ['2학년 2반', 2]], '통계');
    });
    expect((await parts(p)).join()).not.toMatch(/참여/);
    expect(p.excels[0].analysis.sheets[2].why).toMatch(/이 시트는 반별 파일에서 빠졌습니다/);
  });

  it('파일 이름은 한 반인데 이름으로 확인된 다른 반 명단이 있으면 보내지 않고 알린다', async () => {
    const p = await plan((wb) => add(wb, sections((c) => [`2학년 ${c}반`], ['번호', '이름'], (c, n) => [n, nm(c, n)])), '2학년 1반 독서.xlsx');
    expect(ids(p)).toEqual(['- ']);
    expect(p.excels[0].analysis.sheets[0].why).toMatch(/이름은 2학년 1반인데 다른 반\(2학년 2반\) 학생 명단도/);
  });

  it("'학생명'뿐인 여러 반 명단이 소감에 적힌 반으로 통째로 가지 않는다", async () => {
    const p = await plan((wb) => add(wb, [['학생명', '소감'], ['강이루', '2학년 3반과 함께'], ['도담이', '좋았다'], ['고아람', '']]));
    expect(ids(p)).toEqual(['2-1 1 2', '2-2 1']);
  });
});
