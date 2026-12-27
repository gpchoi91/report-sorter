// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/** 보고서 올리기·팀즈 과제 점검 1회차(2026-12-26)에서 찾은 오류의 회귀 시험. 이름은 모두 지어낸 것 */
import type { Workbook } from 'exceljs';
import { IStudent } from './classify';
import { loadExcelJS } from './excelSplit';
import { Graph, GraphError } from './graph';
import { IClassResult, IPlan, buildPlan, notifyTeachers, resplitExcel, runPlan, uploadOnce } from './processor';
import { listAnswerBooks } from './teamsQuiz';
import { STATUS_REPLACED, retireOld, savedMarks, workSchoolYear } from './teamsWork';
import { loadJSZip } from './zip';

const stu = (id: string, name: string): IStudent => ({ grade: +id[0], cls: +id.slice(1, 3), num: +id.slice(3), name });
const ROSTER = [stu('10101', '강이루'), stu('10102', '고아람'), stu('10203', '노을찬'), stu('10204', '도담이'), stu('10301', '라온별'), stu('10302', '마루한')];
const HR = [1, 2, 3].map((c) => ({ grade: 1, cls: c, teacherName: `담${c}`, teacherEmail: `t${c}@school.kr` }));
const ME = { id: 'me', displayName: '도라온', userPrincipalName: 'me@school.kr' };
const COLS = ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'];

async function xlsx(build: (wb: Workbook) => void): Promise<ArrayBuffer> {
  const E = await loadExcelJS();
  const wb = new E.Workbook();
  build(wb);
  const u = new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer);
  return u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;
}
const book = (rows: unknown[][]): Promise<ArrayBuffer> => xlsx((wb) => wb.addWorksheet('응답').addRows(rows));
const fileOf = (path: string, data: ArrayBuffer): File => ({ name: path.split('/').pop(), size: data.byteLength, relPath: path, arrayBuffer: async () => data }) as unknown as File;
const read = async (data: ArrayBuffer): Promise<Workbook> => {
  const E = await loadExcelJS();
  const wb = new E.Workbook();
  await wb.xlsx.load(data);
  return wb;
};
const where = (p: IPlan): string[] => p.items.map((i) => `${i.source} ${i.grade || '-'}-${i.cls || '-'}`);

/** 파일·참여기록·채팅을 메모리에 둔 가짜 드라이브 */
function drive(): { g: Graph; files: { [p: string]: ArrayBuffer }; logs: { [p: string]: string[][] }; chats: string[]; moved: string[] } {
  const files: { [p: string]: ArrayBuffer } = {};
  const logs: { [p: string]: string[][] } = {};
  const chats: string[] = [];
  const moved: string[] = [];
  const item = (p: string): object => ({ id: p, name: p.split('/').pop(), webUrl: `https://x/${p}`, size: files[p] && files[p].byteLength });
  const g = {
    getItemByPath: async (_d: string, p: string) => (/참여기록/.test(p) ? { id: p, name: 'log', webUrl: '' } : files[p] ? item(p) : undefined),
    downloadItem: async (it: { id: string }) => files[it.id],
    listChildren: async () => [],
    ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: '' }),
    upload: async (_d: string, p: string, data: ArrayBuffer, how: string) => {
      let path = p;
      if (files[p] && how === 'fail') throw new GraphError(409, 'exists');
      const dot = p.lastIndexOf('.');
      for (let k = 1; files[path]; k++) path = `${p.slice(0, dot)} ${k}${p.slice(dot)}`;
      files[path] = data;
      return item(path);
    },
    moveItem: async (_d: string, id: string) => moved.push(String(id.split('/').pop())),
    tableColumns: async () => COLS,
    addTableRows: async (_d: string, id: string, _t: string, r: string[][]) => (logs[id] = (logs[id] || []).concat(r)),
    setTableCell: async (_d: string, id: string, _t: string, i: number, c: number, v: string) => {
      logs[id][i][c] = v;
      return true;
    },
    beginSession: async () => undefined,
    call: async (_m: string, p: string) => {
      const m = /items\/(.*)\/workbook/.exec(p);
      return { value: m && /\/rows/.test(p) ? (logs[m[1]] || []).map((r, index) => ({ index, values: [r.slice()] })) : [] };
    },
    findUser: async (mail: string) => ({ id: mail }),
    sendOneOnOne: async (_a: string, to: string) => chats.push(to)
  };
  return { g: g as unknown as Graph, files, logs, chats, moved };
}
const opts = (g: Graph, activity = '탐구'): Parameters<typeof runPlan>[1] => ({ graph: g, driveId: 'd', rootFolder: 'R', year: 2026, activity, homerooms: HR, me: ME, onLog: () => undefined });

/** SharePoint가 올린 문서에 속성을 넣은 것처럼 */
async function promoted(data: ArrayBuffer, more: { [path: string]: (xml: string) => string } = {}): Promise<ArrayBuffer> {
  const zip = await (await loadJSZip()).loadAsync(data);
  zip.file('customXml/item1.xml', '<p/>');
  zip.file('docProps/custom.xml', '<p/>');
  const rels = await zip.file('_rels/.rels')!.async('string');
  zip.file('_rels/.rels', rels.replace('</Relationships>', '<Relationship Id="rX" Type="t" Target="docProps/custom.xml"/></Relationships>'));
  for (const p of Object.keys(more)) zip.file(p, more[p](await zip.file(p)!.async('string')));
  return zip.generateAsync({ type: 'arraybuffer' });
}

describe('반별로 나눈 엑셀을 다시 올리기(TWK-2·TWK-6)', () => {
  const ROWS = [['학번', '이름', '소감'], ['10101', '강이루', '가'], ['10102', '고아람', '나'], ['10203', '노을찬', '다'], ['10301', '라온별', '라']];
  const send = async (g: Graph, data: ArrayBuffer): Promise<IClassResult[]> => {
    const plan = await buildPlan([fileOf('독서기록.xlsx', data)], ROSTER);
    const results = await runPlan(plan.items, opts(g));
    await notifyTeachers({ graph: g, homerooms: HR, me: ME, onLog: () => undefined }, [{ activity: '탐구', results }]);
    return results;
  };

  it('같은 엑셀이면 파일·참여기록·채팅이 한 번만 가고, 내용이 바뀐 반만 새 파일이 생긴다', async () => {
    const f = drive();
    const data = await book(ROWS);
    expect((await send(f.g, data)).map((r) => r.uploaded)).toEqual([1, 1, 1]);
    // 반 전체 파일에 첫 학생의 학번이 붙지 않는다(TWK-6)
    expect(Object.keys(f.files).map((p) => p.split('/').pop())).toEqual(['독서기록_101.xlsx', '독서기록_102.xlsx', '독서기록_103.xlsx']);
    await new Promise((resolve) => setTimeout(resolve, 5)); // 만든 시각이 달라지게
    const again = await send(f.g, data);
    expect(again.map((r) => [r.uploaded, r.already, r.notifySkipped])).toEqual([[0, 1, true], [0, 1, true], [0, 1, true]]);
    expect(Object.keys(f.files)).toHaveLength(3);
    expect(f.chats).toHaveLength(3);
    expect(Object.keys(f.logs).map((k) => f.logs[k].length)).toEqual([2, 1, 1]);
    // 한 칸만 달라도 새 파일로 보관한다
    const changed = await send(f.g, await book(ROWS.map((r) => (r[0] === '10203' ? ['10203', '노을찬', '다시'] : r))));
    expect(changed.map((r) => r.uploaded)).toEqual([0, 1, 0]);
    expect(Object.keys(f.files).filter((p) => /독서기록_102/.test(p))).toHaveLength(2);
  });

  it('담임 알림의 응답만 끊기면 이미 갔을 수 있다고 표시하고(다시 보내기 전에 묻게), 다시 보내 되면 지운다(R3G-1)', async () => {
    const f = drive();
    const g = f.g as unknown as { sendOneOnOne: (a: string, to: string) => Promise<unknown> };
    const real = g.sendOneOnOne;
    const status = [504, 403];
    g.sendOneOnOne = async (a, to) => {
      const st = status.shift();
      if (st !== 403) await real(a, to);
      if (st) throw Object.assign(new Error('x'), { status: st });
      return undefined;
    };
    const r = await send(f.g, await book(ROWS));
    expect(r.map((x) => [x.notified, !!x.notifyMaybe])).toEqual([[false, true], [false, false], [true, false]]);
    expect(r[0].errors.join()).toContain('이미 갔을 수 있습니다');
    expect(r[1].errors.join()).not.toContain('이미 갔을 수 있습니다');
    await notifyTeachers({ graph: f.g, homerooms: HR, me: ME, onLog: () => undefined, force: true }, [{ activity: '탐구', results: [r[0]] }]);
    expect([r[0].notified, !!r[0].notifyMaybe]).toEqual([true, false]);
  });

  it('SharePoint가 문서 속성만 넣은 것은 같은 파일, 글·서식·링크가 다르면 다른 파일', async () => {
    const make = (color: string, url: string): Promise<ArrayBuffer> =>
      xlsx((wb) => {
        const c = wb.addWorksheet('s').getCell('A1');
        c.value = { text: '링크', hyperlink: url };
        c.font = { color: { argb: color } };
      });
    const base = await make('FF000000', 'https://a.example');
    const same = async (now: ArrayBuffer, name = 'a.xlsx'): Promise<boolean> => {
      const f = drive();
      f.files[name] = now;
      return (await uploadOnce(f.g, 'd', name, base)).existed;
    };
    expect(await same(await promoted(base))).toBe(true);
    expect(await same(await make('FF000000', 'https://a.example'), 'a.docx')).toBe(true);
    expect(await same(await make('FFFF0000', 'https://a.example'))).toBe(false);
    expect(await same(await make('FF000000', 'https://b.example'))).toBe(false);
    expect(await same(await promoted(base, { 'xl/sharedStrings.xml': (x) => x.replace('링크', '링커') }))).toBe(false);
    expect(await same(new ArrayBuffer(5))).toBe(false);
    // 다른 형식은 예전처럼 바이트가 같을 때만
    expect(await same(await promoted(base), 'a.zip')).toBe(false);
  });
});

describe('엑셀 줄의 학번과 이름이 다른 학생(TWK-3)', () => {
  const plan = async (rows: unknown[][]): Promise<IPlan> => buildPlan([fileOf('설문.xlsx', await book(rows))], ROSTER);

  it('다른 학생이면 반별 파일에서 빼고 알리며, 열을 고르면 그 열대로 나눈다', async () => {
    const p = await plan([['학번', '이름', '답'], ['10101', '강이루', 'a'], ['10301', '노을찬', 'b'], ['10204', '도담이', 'c'], ['10302', '마루한', 'd']]);
    const sheet = p.excels[0].analysis.sheets[0];
    expect(sheet.unassignedRows).toEqual([3]);
    expect(p.items.map((i) => i.students.map((s) => (s as IStudent).name))).toEqual([['강이루'], ['도담이'], ['마루한']]);
    expect(p.warnings).toHaveLength(1);
    expect(p.warnings![0]).toContain('설문.xlsx › 응답: 3행은 학번과 이름이 서로 다른 학생입니다');
    expect(p.warnings![0]).toContain('반별 파일에서 뺐습니다');
    // 안내에 학생 이름은 넣지 않는다(API 답에도 나가는 글)
    expect(p.warnings![0]).not.toContain('노을찬');
    const byName = await resplitExcel(p, p.excels[0].key, '응답', 2, ROSTER);
    expect(byName.items.map((i) => [i.cls, i.students.length])).toEqual([[1, 1], [2, 2], [3, 1]]);
    expect(byName.warnings).toEqual([]);
    const byId = await resplitExcel(p, p.excels[0].key, '응답', 1, ROSTER);
    expect(byId.items.map((i) => [i.cls, i.students.length])).toEqual([[1, 1], [2, 1], [3, 2]]);
    expect(byId.warnings).toHaveLength(1);
    expect(byId.warnings![0]).toContain('맞는지 확인해 주세요');
  });

  it('학년·반·번호 칸과 한 칸에 적은 학번·이름도 본다', async () => {
    const a = await plan([['학년', '반', '번호', '성명'], [1, 1, 1, '강이루'], [1, 3, 1, '노을찬'], [1, 2, 4, '도담이']]);
    expect(a.excels[0].analysis.sheets[0].clashRows).toEqual([3]);
    const b = await plan([['학번 이름', '답'], ['10101 강이루', 'a'], ['10301 노을찬', 'b'], ['10204 도담이', 'c']]);
    expect(b.excels[0].analysis.sheets[0].clashRows).toEqual([3]);
  });

  it('명단에 없는 학번은 반은 정하고 알린다', async () => {
    const p = await plan([['학번', '이름'], ['10101', '강이루'], ['10199', '새친구'], ['10204', '도담이']]);
    expect(p.items.map((i) => [i.cls, i.students.length])).toEqual([[1, 2], [2, 1]]);
    expect(p.warnings).toEqual([expect.stringContaining('3행의 학번은 학생 명단에 없습니다')]);
  });

  it('별명·짝 이름·꾸밈말이 붙은 이름은 다른 학생으로 보지 않는다', async () => {
    const p = await plan([['학번', '이름', '짝 이름'], ['10101', '이루(1반)', '노을찬'], ['10204', '도담이 학생', '강이루'], ['10302', '한', '라온별']]);
    expect(p.warnings).toEqual([]);
    const q = await plan([['학번', '짝 이름'], ['10101', '노을찬'], ['10204', '강이루']]);
    expect(q.warnings).toEqual([]);
    expect(q.items).toHaveLength(2);
  });
});

describe('엑셀 안의 그림(TWK-4)', () => {
  const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
  const pic = (wb: Workbook, sheet: string, rows: unknown[][]): void => {
    const ws = wb.addWorksheet(sheet);
    ws.addRows(rows);
    ws.addImage(wb.addImage({ buffer: PNG as never, extension: 'png' }), { tl: { col: 1, row: 4 }, ext: { width: 40, height: 30 } });
    ws.addImage(wb.addImage({ buffer: PNG as never, extension: 'png' }), 'B2:C3');
  };

  it('시트째 옮길 때는 그림이 같은 자리에 남는다', async () => {
    const data = await xlsx((wb) => ['10101 강이루', '10102 고아람', '10203 노을찬'].forEach((n) => pic(wb, n, [['실험 보고서'], ['결과', '좋음']])));
    const p = await buildPlan([fileOf('실험.xlsx', data)], ROSTER);
    expect(p.warnings).toEqual([]);
    const books = await Promise.all(p.items.map((i) => read(i.data)));
    expect(books.map((b) => b.worksheets.map((w) => w.getImages().length))).toEqual([[2, 2], [2]]);
    const im = books[0].worksheets[1].getImages();
    expect([im[0].range.tl.nativeRow, im[0].range.tl.nativeCol, im[1].range.br.nativeRow]).toEqual([4, 1, 3]);
    expect(Buffer.from(books[0].getImage(Number(im[0].imageId)).buffer as never).equals(PNG)).toBe(true);
  });

  it('줄로 나눌 때와 차트는 옮기지 못한다고 저장 전에 알린다', async () => {
    const data = await xlsx((wb) => pic(wb, '모음', [['학번', '이름'], ['10101', '강이루'], ['10203', '노을찬']]));
    const p = await buildPlan([fileOf('모음.xlsx', data)], ROSTER);
    expect(p.items).toHaveLength(2);
    expect(p.warnings).toEqual(['모음.xlsx: 그림·차트 2개는 반별 파일에 들어가지 않습니다. 원본은 백업 폴더에 그대로 보관됩니다.']);
    const zip = await (await loadJSZip()).loadAsync(await book([['학번', '이름'], ['10101', '강이루'], ['10203', '노을찬']]));
    zip.file('xl/charts/chart1.xml', '<c/>');
    const q = await buildPlan([fileOf('차트.xlsx', await zip.generateAsync({ type: 'arraybuffer' }))], ROSTER);
    expect(q.warnings).toEqual([expect.stringContaining('차트.xlsx: 그림·차트 1개')]);
    // 열을 다시 골라도 한 번만
    expect((await resplitExcel(p, p.excels[0].key, '모음', 1, ROSTER)).warnings).toHaveLength(1);
  });
});

describe('학번 열을 다시 고르기(TWK-5)', () => {
  it('폴더로 넣은 엑셀도 원본이 목록에 남지 않고, 이름이 같은 다른 엑셀은 그대로 둔다', async () => {
    const mixed = await book([['평가', '대상'], ['10101 10203', '10203'], ['10203 10301', '10301'], ['10301 10101', '10101']]);
    const p = await buildPlan([fileOf('1학년 1반/전체.xlsx', mixed), fileOf('나/전체.xlsx', mixed)], ROSTER);
    expect(where(p)).toEqual(['1학년 1반/전체.xlsx 1-1', '나/전체.xlsx ---']);
    const r = await resplitExcel(p, p.excels[0].key, '응답', 2, ROSTER);
    expect(where(r)).toEqual(['나/전체.xlsx ---', '전체.xlsx 1-1', '전체.xlsx 1-2', '전체.xlsx 1-3']);
    const all = await resplitExcel(r, p.excels[1].key, '응답', 2, ROSTER);
    expect(all.items).toHaveLength(6);
    expect(all.items.every((i) => i.reason === 'excel')).toBe(true);
  });
});

describe('고쳐 낸 학생의 예전 파일(TWK-1·NYR-3)', () => {
  const LOG = 'R/2026학년도/101(담1)/101 참여기록.xlsx';
  const row = (id: string, name: string, file: string): string[] => [id, name, '탐구', '', '도라온', file, '', '', '', '', '제출'];
  const setup = (rows: string[][]): ReturnType<typeof drive> => {
    const f = drive();
    f.logs[LOG] = rows;
    rows.forEach((r) => (f.files[`R/2026학년도/101(담1)/탐구/${r[5]}`] = new ArrayBuffer(1)));
    return f;
  };
  const three = (): string[][] => [row('10101', '강이루', '과제1_10101.docx'), row('10101', '강이루', '과제2_10101.docx'), row('10101', '강이루', 'usb로 낸 것_10101.hwp')];

  it('같은 활동에 모은 다른 과제·컴퓨터에서 올린 파일은 옮기지 않는다', async () => {
    const f = setup(three());
    const files = savedMarks([{ files: { '10101': ['과제1_10101.docx'] } }], ['10101', '10102']);
    expect(files['10102']).toEqual([]);
    expect(JSON.stringify(files)).not.toContain('과제1');
    expect(await retireOld(opts(f.g), HR[0], ['10101'], 's', { files })).toBe(1);
    expect(f.moved).toEqual(['과제1_10101.docx']);
    expect(f.logs[LOG].map((r) => r[10])).toEqual([STATUS_REPLACED, '제출', '제출']);
  });

  it('지문이 없는 예전 기록은 줄이 하나일 때만 옮기고, 여럿이면 두고 알린다', async () => {
    const kept: string[] = [];
    const onKept = (id: string): void => void kept.push(id);
    const f = setup(three().concat([row('10102', '고아람', '과제1_10102.docx')]));
    expect(await retireOld(opts(f.g), HR[0], ['10101', '10102'], 's', { onKept })).toBe(1);
    expect(f.moved).toEqual(['과제1_10102.docx']);
    expect(kept).toEqual(['10101']);
  });

  it('같은 학번을 쓰던 다른 학생의 줄은 그대로 둔다', async () => {
    const f = setup([row('10101', '떠난이', '과제1_10101.docx')]);
    expect(await retireOld(opts(f.g), HR[0], ['10101'], 's', { students: ROSTER })).toBe(0);
    expect(f.logs[LOG][0][10]).toBe('제출');
  });

  it('저장 결과에 학번별 파일 이름이 남는다', async () => {
    const f = drive();
    const p = await buildPlan([fileOf('10101 가.hwp', new ArrayBuffer(2)), fileOf('10101 나.hwp', new ArrayBuffer(2))], ROSTER);
    expect((await runPlan(p.items, opts(f.g)))[0].files).toEqual({ '10101': ['10101 가.hwp', '10101 나.hwp'] });
  });
});

it('팀즈 과제의 학생 찾기는 달력이 아니라 명단의 학년도로 한다(NYR-3)', () => {
  const feb = new Date(2027, 1, 25);
  const settings = {} as never;
  expect(workSchoolYear({ settings, rosterYear: 2026 }, feb)).toBe(2026);
  expect(workSchoolYear({ settings, rosterYear: 2027 }, feb)).toBe(2027);
  // 3월에 명단을 아직 안 바꿨으면 지난 학년도, 표시가 없어 짐작뿐이면 달력대로
  expect(workSchoolYear({ settings, rosterYear: 2026 }, new Date(2027, 2, 3))).toBe(2026);
  expect(workSchoolYear({ settings }, new Date(2027, 2, 3))).toBe(2027);
});

it('맨 위 폴더에 파일이 200개 넘어도 뒤쪽의 응답 엑셀을 찾는다(COR-3)', async () => {
  const raw = (id: string, name: string): object => ({ id, name, webUrl: '', lastModifiedDateTime: '2026-12-26', parentReference: { driveId: 'd1' } });
  const call = async (_m: string, p: string): Promise<unknown> => {
    if (p === 'https://next/2') return { value: [raw('q', '빛 퀴즈.xlsx')] };
    if (p.indexOf('/me/drive/root/children') === 0) return { value: [raw('a', '회의.xlsx')], '@odata.nextLink': 'https://next/2' };
    return { value: [] };
  };
  expect((await listAnswerBooks({ call } as never, 't', '빛 퀴즈')).books.map((b) => b.id)).toEqual(['q', 'a']);
});
