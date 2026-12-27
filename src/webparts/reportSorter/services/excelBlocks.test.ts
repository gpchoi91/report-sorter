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

async function plan(build: (wb: Workbook) => void, file = '활동 결과.xlsx', roster = ROSTER): Promise<IPlan> {
  const E = await loadExcelJS();
  const wb = new E.Workbook();
  build(wb);
  const u = new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer);
  const data = u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
  return buildPlan([{ name: file, size: data.byteLength, arrayBuffer: async () => data } as unknown as File], roster);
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

/** 7회차에 어긋났던 모양: 어느 학생·어느 반으로 정하는지(이름은 모두 지어낸 것. '한겨울'은 2-1과 2-2에 한 명씩) */
describe('낸 학생과 반을 정하는 모양 모음(R7B-1~5)', () => {
  const id = (c: number, n: number): number => 20000 + c * 100 + n;
  const both = (f: (c: number, n: number) => Row): Row[] => [1, 2].map((c) => N3.map((n) => f(c, n))).reduce((a, b) => a.concat(b));
  const N4 = [1, 2, 3, 4];
  const ALL = ['2-1 1 2 3', '2-2 1 2 3'];

  it.each<[string, Row[], string, string, string[]]>([
    // R7B-1: 반 뒤의 월·일·명·인·분은 번호가 아니다
    ['반별 제목의 12월(번호·이름)', sections((c) => [`2학년 ${c}반 12월 독서기록`], ['번호', '이름'], (c, n) => [n, nm(c, n)]), '독서.xlsx', 'Sheet1', ALL],
    ['반별 제목의 1인 1역', sections((c) => [`2학년 ${c}반 1인 1역`], ['역할', '이름'], (c, n) => ['칠판', nm(c, n)]), '역할.xlsx', 'Sheet1', ALL],
    ['반별 제목의 25명', sections((c) => [`2학년 ${c}반 25명 명단`], ['번호', '이름'], (c, n) => [n, nm(c, n)]), '명단.xlsx', 'Sheet1', ALL],
    ['글만 있는 회의록 제목', [['2학년 1반 12월 학급회의록'], ['안건', '학급 문집']], '회의록.xlsx', 'Sheet1', ['2-1 ']],
    ['파일 이름의 12월', [['번호', '이름'], ...N3.map((n) => [n, nm(1, n)])], '2학년 1반 12월 독서기록.xlsx', 'Sheet1', ['2-1 1 2 3']],
    ['시트 이름의 3월', [['번호', '이름'], ...N3.map((n) => [n, nm(1, n)])], '활동.xlsx', '2학년 1반 3월', ['2-1 1 2 3']],
    ['한 학생 보고서의 설문 대상 25명', [['탐구 보고서'], ['2학년 1반 1번 이름: 강이루'], ['설문 대상', '2학년 3반 25명, 2학년 2반 26명'], ['예', 30]], '탐구.xlsx', 'Sheet1', ['2-1 1']],
    // R7B-2: 예시는 학생이 아니다
    ['폼: 긴 질문에 예시 학번', [['타임스탬프', '학번을 5자리 숫자로 입력해 주세요 (예: 20301)', '오늘 활동에서 배운 점을 적어 주세요'], ...both((c, n) => ['x', id(c, n), '좋음'])], '응답.xlsx', 'Sheet1', ALL],
    ['폼: 한 칸 질문에 예시 학생', [['타임스탬프', '학년 반 번호 이름 (예: 2학년 3반 1번 바다솔)', '소감'], ...both((c, n) => ['x', `2학년 ${c}반 ${n}번 ${nm(c, n)}`, '좋음'])], '응답.xlsx', 'Sheet1', ALL],
    ['폼: 네 자리로 적은 응답은 이름으로', [['타임스탬프', '학번과 이름을 적어 주세요 (예: 20301 바다솔)', '소감'], ...both((c, n) => ['x', `2${c}0${n} ${nm(c, n)}`, '좋음'])], '응답.xlsx', 'Sheet1', ALL],
    ['양식의 예시 줄(학번 칸)', [['학번', '이름'], ['예) 20301', '바다솔'], ...both((c, n) => [id(c, n), nm(c, n)])], '신청.xlsx', 'Sheet1', ALL],
    ['양식의 예시 줄(맨 앞 칸)', [['연번', '학번', '이름'], ['예시', 20301, '바다솔'], ...both((c, n) => [n, id(c, n), nm(c, n)])], '신청.xlsx', 'Sheet1', ALL],
    ['반별 구역의 예시 줄', [1, 2].map((c): Row[] => [[`2학년 ${c}반`], ['번호', '이름'], ['예)', nm(c, 4)], ...N3.map((n): Row => [n, nm(c, n)]), []]).reduce((a, b) => a.concat(b)), '명단.xlsx', 'Sheet1', ALL],
    // R7B-3: 이름이 같은 학생은 반이 확실할 때만
    ['같은 이름: 파일 이름에 반', [['번호', '이름'], ...N4.map((n) => [n, nm(1, n)])], '2학년 1반 자율활동.xlsx', 'Sheet1', ['2-1 1 2 3 4']],
    ['같은 이름: 제목에 반(2-1)', [['2-1 자율활동'], ['순번', '이름'], ...N4.map((n) => [n, nm(1, n)])], '활동.xlsx', 'Sheet1', ['2-1 1 2 3 4']],
    ['같은 이름: 시트 이름 2-2', [['이름', '내용'], ...N4.map((n) => [nm(2, n), '좋음'])], '활동.xlsx', '2-2', ['2-2 1 2 3 4']],
    ['같은 이름: 시트 이름 1반', [['번호', '이름'], ...N4.map((n) => [n, nm(1, n)])], '2학년 활동.xlsx', '1반', ['2-1 1 2 3 4']],
    ['같은 이름: 반 칸(2-1)', [['반을 고르세요', '번호', '성명'], ...[2, 1].map((c) => N4.map((n): Row => [`2-${c}`, n, nm(c, n)])).reduce((a, b) => a.concat(b))], '응답.xlsx', 'Sheet1', ['2-1 1 2 3 4', '2-2 1 2 3 4']],
    ['같은 이름: 반은 안 적혔지만 번호가 모두 진짜 번호', [['번호', '이름'], ...N4.map((n) => [n, nm(1, n)])], '활동.xlsx', 'Sheet1', ['2-1 1 2 3 4']],
    ['같은 이름: 반을 모르고 번호는 순번', [['번호', '이름'], ...[4, 1, 2, 3].map((n, i) => [i + 1, nm(1, n)])], '활동.xlsx', 'Sheet1', ['2-1 1 2 3']],
    ['같은 이름: 여러 반이 섞이고 반 칸 없음', [['이름', '내용'], ...both((c, n) => [nm(c, n), '좋음']), ['한겨울', '좋음']], '활동.xlsx', 'Sheet1', ALL],
    // R7B-4: 짝·멘토는 낸 학생이 아니다
    ['학생명 | 멘토 이름(제목에 한 반)', [['2학년 1반'], ['번호', '학생명', '멘토 이름'], ...N3.map((n) => [n, nm(1, n), nm(3, n)])], '멘토링.xlsx', 'Sheet1', ['2-1 ']],
    ['반별 구역의 학생명 | 짝 이름', sections((c) => [`2학년 ${c}반`], ['번호', '학생명', '짝 이름'], (c, n) => [n, nm(c, n), nm(c, (n % 3) + 1)]), '짝.xlsx', 'Sheet1', ALL],
    ['학급 | 학생명 | 추천 친구 이름', [['학급', '학생명', '추천 친구 이름'], ...both((c, n) => [`2학년 ${c}반`, nm(c, n), nm(c, (n % 3) + 1)])], '추천.xlsx', 'Sheet1', ALL],
    ['멘토 이름이 앞에 있음', [['멘토 이름', '이름'], ...both((c, n) => [nm(3, n), nm(c, n)])], '멘토링.xlsx', 'Sheet1', ALL],
    ['참가자 | 멘토 학번', sections((c) => [`2학년 ${c}반`], ['번호', '참가자', '멘토 학번'], (c, n) => [n, nm(c, n), id(3, n)]), '멘토링.xlsx', 'Sheet1', ALL],
    ['본인 칸이 없는 멘토·멘티 표는 예전처럼', [['멘토 이름', '멘티 이름'], ...N3.map((n) => [nm(1, n), nm(2, n)])], '멘토링.xlsx', 'Sheet1', ['2-1 1 2 3']],
    // R7B-5: 두 단으로 만든 명단
    ['두 단 서명부(파일 이름에 반, 같은 이름 포함)', [['안전교육 서명부'], ['번호', '성명', '서명', '번호', '성명', '서명'], [1, nm(1, 1), '', 3, nm(1, 3), ''], [2, nm(1, 2), '', 4, nm(1, 4), '']], '2학년 1반 서명부.xlsx', 'Sheet1', ['2-1 1 3 2 4']],
    ['두 단 서명부(학번, 오른쪽 끝이 빔)', [['학번', '성명', '학번', '성명'], [id(1, 1), nm(1, 1), id(1, 3), nm(1, 3)], [id(1, 2), nm(1, 2)]], '서명부.xlsx', 'Sheet1', ['2-1 1 3 2']],
    ['반별 구역마다 두 단', [1, 2].map((c): Row[] => [[`2학년 ${c}반`], ['번호', '이름', '번호', '이름'], [1, nm(c, 1), 3, nm(c, 3)], [2, nm(c, 2), 4, nm(c, 4)], []]).reduce((a, b) => a.concat(b)), '서명부.xlsx', 'Sheet1', ['2-1 1 3 2 4', '2-2 1 3 2 4']],
    // 견주다 찾은 것: 적힌 학생이 모두 한 반인데 제목이 다른 반이거나, 다른 반은 '상대 반' 칸에만 있음
    ['시트 이름·학생은 2-2, 제목만 2-1로 남음', [['2학년 1반 독서'], ['순번', '학생명'], ...N3.map((n) => [n, nm(2, n)])], '활동.xlsx', '2반', ['2-2 1 2 3']],
    ['학생은 모두 2-2인데 제목은 2-1', [['2학년 1반 독서'], ['순번', '학생명'], ...[3, 1, 2].map((n, i) => [i + 1, nm(2, n)])], '활동.xlsx', 'Sheet1', ['- ']],
    ['둘뿐이어도 학생이 모두 제목과 다른 반', [['2학년 1반 독서'], ['학생명', '소감'], [nm(2, 1), '좋음'], [nm(2, 3), '']], '활동.xlsx', 'Sheet1', ['- ']],
    ['상대 반 칸에만 다른 반', [['학급', '대표자', '상대 반'], ...N3.map((n) => ['2학년 1반', nm(1, n), `2학년 ${n + 1}반`])], '경기.xlsx', 'Sheet1', ['2-1 ']]
  ])('%s', async (_n, rows, file, sheet, want) => {
    const p = await plan((wb) => add(wb, rows, sheet), file);
    expect(ids(p).sort()).toEqual(want);
  });

  it('파일 이름의 반 뒤 숫자: 월·일·명·인·분·날짜·범위는 번호가 아니고, 번호와 이름은 예전처럼', () => {
    const student = (f: string): string => { const c = classifyPath(f, ROSTER); return `${c.grade}-${c.cls} ${(c.students || []).map((s) => s.num).join()}`; };
    ['3월 자율활동', '1일차 활동', '3일간 기록', '2명 발표', '1인 1역', '4인조 토론', '3분 말하기', '1박2일', '2번째 활동', '3D프린팅', '2.24 활동', '1번~3번', '1-3번'].forEach((t) =>
      expect([t, student(`2학년 1반 ${t}.hwp`)]).toEqual([t, '2-1 '])
    );
    ['1번 강이루', '1 강이루', '1강이루', '1', '1.강이루', '1번', '1일기', '1분석 보고서', '01번'].forEach((t) => expect([t, student(`2학년 1반 ${t}.hwp`)]).toEqual([t, '2-1 1']));
    // 폴더 이름의 번호, 성이 명·인인 학생
    expect(student('2학년 1반 2/사진.jpg')).toBe('2-1 2');
    expect(classifyPath('2학년 1반 3명가온.hwp', [stu('20103', '명가온')]).student).toMatchObject({ num: 3 });
  });

  it('정하지 못한 같은 이름·두 단 오른쪽 학생·예시 줄은 까닭과 함께 알린다', async () => {
    const twin = await plan((wb) => add(wb, [['이름'], ['강이루'], ['도담이'], ['한겨울']]));
    expect(twin.excels[0].analysis.sheets[0].unassignedRows).toEqual([4]);
    expect(twin.warnings!.join()).toMatch(/4행은 이름이 같은 학생이 학교에 여럿이라.*학번 칸을 넣어/);
    const right = await plan((wb) => add(wb, [['번호', '이름', '번호', '이름'], [1, '강이루', 2, '없는이'], [3, '노을찬', 2, '고아람']]));
    expect(ids(right)).toEqual(['2-1 1 3 2']);
    expect(right.warnings!.join()).toMatch(/2행은 한 줄에 학생이 둘인데, 오른쪽 학생은 확인하지 못해/);
  });

  it('본인 이름을 못 찾은 줄은 팀장·오른쪽 단 학생으로 대신하지 않고 알린다, 띄어 쓴 이름은 찾는다(R8A-1)', async () => {
    const lead = await plan((wb) => add(wb, [['연번', '이름', '팀장 이름'], [1, '강 이 루', '바다솔'], [2, '고아람', '바다솔'], [3, '새로온이', '바다솔'], [4, '도담이', '바다솔'], [5, '라온별', '바다솔']]));
    expect(ids(lead).sort()).toEqual(['2-1 1 2', '2-2 1 2']);
    expect(lead.excels[0].analysis.sheets[0].unassignedRows).toEqual([4]);
    const two = await plan((wb) => add(wb, [['번호', '성명', '번호', '성명'], [1, '강이루', 3, '노을찬'], [2, '새로온이', 1, '고아람']]), '2학년 1반 서명부.xlsx');
    expect(two.excels[0].analysis.sheets[0].hits.map((h) => h.row)).not.toContain(3);
  });

  it.each<[string, Row, (c: number, n: number) => Row]>([
    ['작성자(선생님) | 학생 이름', ['작성자', '학생 이름', '관찰'], (c, n) => ['봄가람', nm(c, n), '좋음']],
    ['응답자(보호자) | 이름', ['응답자', '이름'], (c, n) => ['보호자', nm(c, n)]],
    ['학생(참여 표시) | 성명', ['학생', '성명'], (c, n) => ['O', nm(c, n)]],
    ['번호 없이 학년 | 반 | 이름(R9A-2)', ['학년', '반', '이름'], (c, n) => [2, c, nm(c, n)]]
  ])('이름 칸이 둘이면 학생 이름 칸을 먼저 본다(R9A-1): %s', async (_n, head, row) => {
    const p = await plan((wb) => add(wb, [head, ...both(row)]));
    expect(ids(p).sort()).toEqual(ALL);
  });

  it('번호 없는 학년 | 반 | 이름 표에 한 학생만 여러 줄이어도 그 반으로 가고, 내용에 적힌 다른 반으로 가지 않는다(R10A-1)', async () => {
    for (const memo of ['책을 읽음', '2학년 3반과 함께 캠페인을 함', '20201 학생을 도움']) {
      const p = await plan((wb) => add(wb, [['학년', '반', '이름', '내용'], ...N3.map((): Row => [2, 1, '강이루', memo])]));
      expect([memo, ids(p)]).toEqual([memo, ['2-1 1']]);
    }
  });

  it('한 학생 기록은 합계·느낀 점까지 통째로 간다(R11A-1)', async () => {
    const p = await plan((wb) => add(wb, [['학년', '반', '번호', '이름', '내용'], ...N3.map((n): Row => [2, 1, 1, '강이루', `활동 ${n}`]), ['합계', '', '', '', '3회'], ['', '', '', '', '느낀 점']]));
    expect(ids(p)).toEqual(['2-1 1']);
    expect((await parts(p))[0]).toMatch(/합계,,,,3회 \/ ,,,,느낀 점$/);
  });

  it('한 학생만 적힌 시트도 그 학생 반으로 가고, 내용에 적힌 다른 반으로 가지 않는다(R12A-1)', async () => {
    const H: Row = ['학년', '반', '번호', '이름', '내용'];
    for (const [name, memo] of [['2-2', '글'], ['환경 캠페인', '글'], ['5월', '글'], ['2-2', '2학년 3반과 함께 캠페인을 함']]) {
      const p = await plan((wb) => {
        add(wb, [H, ...N3.map((n): Row => [2, 1, n, nm(1, n), '글'])], '가');
        return add(wb, [H, [2, 2, 3, nm(2, 3), memo]], name);
      });
      expect([name, memo, ids(p).sort()]).toEqual([name, memo, ['2-1 1 2 3', '2-2 3']]);
    }
  });

  it('다른 반 학생이 함께 적힌 한 짝·한 팀 일지는 앞 학생 반으로 정하지 않는다(R13A-1)', async () => {
    const pair = await plan((wb) => add(wb, [['날짜', '멘토 이름', '멘티 이름', '내용'], ...N3.map((n): Row => [`4월 ${n}일`, nm(1, 1), nm(3, 1), '글'])]));
    expect(pair.items.filter((i) => i.cls)).toEqual([]);
    const team = await plan((wb) => add(wb, [['날짜', '학번', '내용'], ...N3.map((n): Row => [`4월 ${n}일`, '20101, 20301', '글'])]));
    expect(team.items.filter((i) => i.cls)).toEqual([]);
  });

  it('참가자가 없어 머리글만 있는 반 시트가 있어도 나머지 반은 나뉜다(R14A-1)', async () => {
    const p = await plan((wb) => {
      [1, 2, 3].forEach((c) => add(wb, [['번호', '이름', '활동'], ...(c === 3 ? [] : N3.map((n): Row => [n, nm(c, n), '글']))], `2학년 ${c}반`));
      return wb.worksheets[0];
    });
    expect(ids(p).filter((x) => /\d$/.test(x)).sort()).toEqual(['2-1 1 2 3', '2-2 1 2 3']);
    expect(p.items.every((i) => i.grade === 2)).toBe(true);
  });

  it('한 학생 기록의 한 줄에 다른 학생 학번이 있으면 통째로 그 반에 보내지 않는다(R14A-2)', async () => {
    const p = await plan((wb) => add(wb, [['날짜', '이름', '내용'], ...[1, 2, 3, 4].map((n): Row => [`4월 ${n}일`, nm(1, 1), n === 2 ? `20301 ${nm(3, 1)}와 다툼` : '상담'])]));
    expect(ids(p)).toEqual(['2-1 1 1 1']);
  });

  it('시트 이름의 학생과 줄의 학생이 같으면 밑에 다른 줄이 있어도 통째로 간다(R14A-3)', async () => {
    const p = await plan((wb) => {
      [1, 2].forEach((c) => add(wb, [['학년', '반', '번호', '이름'], [2, c, 1, nm(c, 1)], ['주제', '물'], ['내용', '긴 글']], nm(c, 1)));
      return wb.worksheets[0];
    });
    expect(ids(p).sort()).toEqual(['2-1 1', '2-2 1']);
    expect((await parts(p)).every((x) => /긴 글/.test(x))).toBe(true);
  });

  it('반 시트에 두 명뿐이고 한 줄에 다른 반 학생 학번이 있어도 그 반으로 가지 않는다(R15A-1)', async () => {
    const p = await plan((wb) => {
      add(wb, [['번호', '이름', '활동'], [3, nm(1, 3), '청소'], [4, nm(1, 4), `20301 ${nm(3, 1)}와 함께`]], '2학년 1반');
      return add(wb, [['번호', '이름', '활동'], ...N3.map((n): Row => [n, nm(2, n), '청소'])], '2학년 2반');
    });
    expect(ids(p).some((x) => /^2-3/.test(x))).toBe(false);
  });

  it('개인 보고서 끝의 함께한 친구를 낸 학생으로 보지 않는다(R15A-2)', async () => {
    const p = await plan((wb) => add(wb, [['독서 활동지'], ['학번', 20104, '이름', nm(1, 4)], ['책 이름', '데미안'], ['추천할 친구', `20103 ${nm(1, 3)}`]]));
    expect(ids(p).some((x) => / 3\b/.test(x))).toBe(false);
  });

  it("학번이 밀린 명단은 시트 이름이 '2-1_12월'이어도 한 학생 것으로 보내지 않는다(R15A-3)", async () => {
    const p = await plan((wb) => add(wb, [['학번', '이름'], ...N3.map((n): Row => [20100 + n, nm(1, n + 1)])], '2-1_3월'));
    expect(p.items.filter((i) => i.cls)).toEqual([]);
  });

  it('여러 명이 쓴 보고서를 끝줄의 발표자·추천한 친구 반으로 보내지 않는다(R16A-1)', async () => {
    const who = (c: number, n: number): string => `${20000 + c * 100 + n} ${nm(c, n)}`;
    const p = await plan((wb) => add(wb, [['모둠원', who(1, 1), who(1, 2), who(3, 1)], ['활동 이름', '캠페인'], ['발표자', who(3, 1)]]));
    expect(p.items.filter((i) => i.cls)).toEqual([]);
    const q = await plan((wb) => add(wb, [['모둠원', who(1, 1), who(1, 2)], ['책 이름', '데미안'], ['추천할 친구', who(1, 4)]]));
    expect(ids(q).some((x) => / 4\b/.test(x))).toBe(false);
  });

  it("머리글이 '학생명'이어도 내용에 적힌 다른 반 학생 학번으로 가지 않는다(R16A-2)", async () => {
    const rows = (c: number, memo: string): Row[] => [['번호', '학생명', '활동'], ...N3.map((n): Row => [n, nm(c, n), n === 2 ? memo : '청소'])];
    const memo = `20301 ${nm(3, 1)}와 함께`;
    expect(ids(await plan((wb) => add(wb, rows(1, memo)))).some((x) => /^2-3/.test(x))).toBe(false);
    const p = await plan((wb) => {
      add(wb, rows(1, memo), '2학년 1반');
      return add(wb, rows(2, '청소'), '2학년 2반');
    });
    expect(ids(p).some((x) => /^2-3/.test(x))).toBe(false);
  });

  it("시트 이름이 '2-1반'이면 내용에 적힌 '2학년 3반과 함께'보다 시트 이름의 반으로(R16A-4)", async () => {
    const p = await plan((wb) => {
      add(wb, [['번호', '이름', '활동'], [3, nm(1, 3), '2학년 3반과 함께 캠페인'], ['합계']], '2-1반');
      return add(wb, [['번호', '이름', '활동'], ...N3.map((n): Row => [n, nm(2, n), '청소'])], '2-2반');
    });
    expect(ids(p).map((x) => x.slice(0, 3))).toEqual(['2-1', '2-2']);
  });

  it("'학번 | 20108 | 이름 | ○○○' 줄을 머리글로 보아 모둠원 반으로 나누지 않는다(R16A-3)", async () => {
    const p = await plan((wb) => add(wb, [['학번', 20104, '이름', nm(1, 4)], ['모둠원1', `20103 ${nm(1, 3)}`], ['모둠원2', `20301 ${nm(3, 1)}`], ['활동 이름', '캠페인'], ['내용', '청소']]));
    expect(p.items.filter((i) => i.cls)).toEqual([]);
  });

  it("'조원1 | 20103 ○○○'·'학생명 | ○○○' 줄도 머리글로 보아 모둠원 반으로 나누지 않는다(R17A-1)", async () => {
    const who = (c: number, n: number): string => `${20000 + c * 100 + n} ${nm(c, n)}`;
    const writers: Row[][] = [[['학번', 20104, '이름', nm(1, 4)]], [['학번', 20104], ['학생명', nm(1, 4)]]];
    for (const w of writers) {
      for (const l of ['조원', '참가자', '학생']) {
        const p = await plan((wb) => add(wb, [...w, [`${l}1`, who(1, 1)], [`${l}2`, who(3, 1)], [`${l}3`, who(1, 2)], ['활동 이름', '캠페인']]));
        expect(p.items.map((i) => i.cls).filter((c) => !!c)).toEqual([]);
      }
    }
  });

  it("가로로 합친 '1학기 소계' 줄을 1학년 1반 학생으로 읽지 않는다(R11A-2)", async () => {
    const p = await plan((wb) => {
      const ws = add(wb, [['학년', '반', '번호', '이름', '내용'], ...N3.map((n): Row => [2, 1, n, nm(1, n), '글']), ['1학기 소계', '', '', '', ''], ['3월', '', '', '', '']]);
      ws.mergeCells('A5:D5');
      ws.mergeCells('A6:D6');
      return ws;
    });
    expect(ids(p)).toEqual(['2-1 1 2 3']);
  });

  it("파일 이름의 '(예시)' 뒤 학번·이름·반은 읽고, '예) 10101'은 읽지 않는다(R8A-2)", () => {
    const id = (f: string): string => { const c = classifyPath(f, ROSTER); return `${c.grade}-${c.cls} ${(c.students || []).map((s) => s.num).join()}`; };
    ['(예시) 탐구보고서_20101 강이루.hwp', '[예시]탐구_20101 강이루.hwp', '탐구보고서(작성 예시) 20101.pdf', '탐구보고서(예시)_강이루.hwp', '(보고서 예시) 20101 강이루.hwp'].forEach((f) => expect([f, id(f)]).toEqual([f, '2-1 1']));
    expect(id('(예시)2학년 1반 자율활동.hwp')).toBe('2-1 ');
    expect(classifyPath('예) 20101 강이루.hwp', ROSTER).reason).toBe('none');
  });

  it("명단에 '한가람B'로 적힌 학생이 학번과 '한가람'을 적어도 그 학생이다(R8A-3)", async () => {
    const list = [stu('20101', '한가람'), stu('20105', '한가람B'), stu('20202', '라온별')];
    const p = await plan((wb) => add(wb, [['학번', '이름'], [20101, '한가람'], [20105, '한가람'], [20202, '라온별']]), '응답.xlsx', list);
    expect(ids(p).sort()).toEqual(['2-1 1 5', '2-2 2']);
  });

  it('학번이 하나씩 밀린 명단은 한 학생 보고서로 보지 않고 열을 고르게 한다(R8A-4)', async () => {
    const p = await plan((wb) => add(wb, [['학번', '이름'], [20102, '강이루'], [20103, '고아람'], [20104, '노을찬']]), '2학년 1반 명단.xlsx');
    const s = p.excels[0].analysis.sheets[0];
    expect(s).toMatchObject({ mode: 'unknown', why: expect.stringContaining('이름 열을') });
    expect(s.columns.map((c) => c.title)).toEqual(['학번', '이름']);
    expect(p.items.some((i) => (i.students || []).length > 0)).toBe(false);
    expect(ids(await resplitExcel(p, p.excels[0].key, '전체', 2, ROSTER))).toEqual(['2-1 1 2 3']);
  });

  it('안내 시트의 예시 학번으로 안내 시트가 그 반에 가지 않는다', async () => {
    const p = await plan((wb) => {
      add(wb, [['작성 방법'], ['1. 학번은 5자리(예: 20301)로 적습니다']], '안내');
      add(wb, [['학번', '이름'], ...both((c, n) => [id(c, n), nm(c, n)])], '명단');
    });
    expect(ids(p)).toEqual(ALL);
  });

  it('이름 열을 직접 골라도 같은 이름 학생을 파일 이름의 반으로 찾는다', async () => {
    const p = await plan((wb) => add(wb, [['번호', '이름'], ...N4.map((n) => [n, nm(1, n)])]), '2학년 1반 활동.xlsx');
    expect(ids(await resplitExcel(p, p.excels[0].key, '전체', 2, ROSTER))).toEqual(['2-1 1 2 3 4']);
  });
});
