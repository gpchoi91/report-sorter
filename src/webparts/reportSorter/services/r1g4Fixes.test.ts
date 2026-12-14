// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));

import { TextDecoder as NodeTextDecoder, TextEncoder as NodeTextEncoder } from 'util';

const g0 = global as unknown as Record<string, unknown>;
if (!g0.TextEncoder) g0.TextEncoder = NodeTextEncoder;
if (!g0.TextDecoder) g0.TextDecoder = NodeTextDecoder;

/**
 * 2.4.1 1회차 고침(C-1·C-2·C-3·U-1·U-2) 회귀 테스트. 학생·선생님 이름과 주소는 모두 지어낸 값이다.
 */
import { DEFAULT_CONFIG, IAppConfig, IAppData } from './config';
import { IHomeroom, IStudent } from './classify';
import { EXPORT_DENIED_MSG, buildStudentExport, exportScope } from './studentExport';
import { DETAIL_HEAD, IStudentDetail, detailRows, parseStudentDetails } from './myClass';
import { DETAIL_UNREAD_STOP, detailSaveCheck, mergePrevious, readDetail, saveDetail, textWorkbook } from './myClassStore';
import { askSnapshot, asksFromSnapshot, joinAskSnapshot } from './setukAsk';
import { IPlanItem, moveItemToClass, runPlan } from './processor';
import { excelTextValue } from './excelSplit';
import { Graph, IDriveItem } from './graph';

const cfg: IAppConfig = { ...DEFAULT_CONFIG, feedbackEmail: 'boss@school.test' };
const hrs: IHomeroom[] = [
  { grade: 1, cls: 1, teacherName: '가담임', teacherEmail: 'ga@school.test' },
  { grade: 1, cls: 2, teacherName: '나담임', teacherEmail: 'na@school.test' }
];
const studs: IStudent[] = [
  { grade: 1, cls: 1, num: 1, name: '가학생' },
  { grade: 1, cls: 1, num: 2, name: '나학생' },
  { grade: 1, cls: 2, num: 1, name: '다학생' },
  { grade: 1, cls: 2, num: 3, name: '같은이름' },
  { grade: 1, cls: 1, num: 5, name: '같은이름' }
];
const me = (mail: string): IAppData['me'] => ({ id: mail, displayName: '선생님', mail, userPrincipalName: mail });
const appData = (mail: string): IAppData =>
  ({ driveId: 'd', rosterDriveId: 'd', homerooms: hrs, students: studs, me: me(mail), settings: {}, settingsLoc: { driveId: 'd', path: 'S' }, config: cfg } as unknown as IAppData);

describe('C-1 학생 정보 엑셀은 관리자 전교생·담임 내 반만', () => {
  it('관리자는 전교생', () => {
    expect(exportScope(cfg, appData('boss@school.test'))).toEqual({ kind: 'all' });
  });
  it('담임은 맡은 반만', () => {
    expect(exportScope(cfg, appData('na@school.test'))).toEqual({ kind: 'classes', classes: [{ grade: 1, cls: 2 }] });
  });
  it('담임도 관리자도 아니면 막고 까닭을 보인다', () => {
    const sc = exportScope(cfg, appData('other@school.test'));
    expect(sc).toEqual({ kind: 'none', why: EXPORT_DENIED_MSG });
  });
  it('담임이 아닌 선생님이 함수를 바로 불러도 파일을 읽기 전에 막힌다', async () => {
    const graph = { getItemByPath: jest.fn() } as unknown as Graph;
    await expect(buildStudentExport(graph, cfg, appData('other@school.test'))).rejects.toThrow(EXPORT_DENIED_MSG);
    expect((graph as unknown as { getItemByPath: jest.Mock }).getItemByPath).not.toHaveBeenCalled();
  });
  it('담임 내보내기는 다른 반 상세 파일을 읽지 않고, 다른 반 학생이 들어가지 않는다', async () => {
    const asked: string[] = [];
    const graph = {
      getItemByPath: async (_d: string, p: string) => {
        asked.push(p);
        return undefined;
      }
    } as unknown as Graph;
    const r = await buildStudentExport(graph, cfg, appData('na@school.test'), new Date(2026, 5, 1));
    expect(r.count).toBe(2);
    expect(asked.some((p) => /1-1|1학년 1반|101/.test(p))).toBe(false);
    expect(r.name).toContain('1-2반');
  });
});

describe('C-2 학생 상세 저장: 읽지 못한 줄은 막고, 덧붙인 열은 지키기', () => {
  const rows = [
    ['학년', '반', '번호', '이름', '학번', 'MS 계정', '생년월일', '학생 전화', '보호자 전화', '비고', '명단', '희망 진로', ''],
    ['1', '1', '1', '가학생', '10101', '', '', '', '', '', '', '의사', ''],
    ['1', '1', '2', '나학생', '10102', '', '', '', '', '', '', '', '메모칸']
  ];
  it('반 파일을 읽을 때만(keepExtra) 앱이 모르는 열을 들고, 저장 줄 뒤에 그대로 쓴다', () => {
    const plain = parseStudentDetails(rows);
    expect(plain.list[0].extra).toBeUndefined();
    const kept = parseStudentDetails(rows, { keepExtra: true }).list;
    expect(kept[0].extra).toEqual({ '희망 진로': '의사', '추가 열 13': '' });
    const out = detailRows(kept);
    expect(out[0]).toEqual(DETAIL_HEAD.concat(['희망 진로', '추가 열 13']));
    expect(out[1].slice(-2)).toEqual(['의사', '']);
    expect(out[2].slice(-2)).toEqual(['', '메모칸']);
    // 다시 읽어도 같은 값(머리글 이름이 붙어 그대로 이어짐)
    const again = parseStudentDetails(out, { keepExtra: true }).list;
    expect(again.map((d) => d.extra)).toEqual(kept.map((d) => d.extra));
  });
  it('덧붙인 열이 없으면 예전과 같은 11칸', () => {
    const d: IStudentDetail = { id: '10101', grade: 1, cls: 1, num: 1, name: '가학생' };
    expect(detailRows([d])[0]).toEqual(DETAIL_HEAD);
    expect(detailRows([d])[1]).toHaveLength(DETAIL_HEAD.length);
  });
  it('관리자가 다시 올려도 담임이 덧붙인 열은 이어받는다', () => {
    const prev = parseStudentDetails(rows, { keepExtra: true }).list;
    const m = mergePrevious([{ id: '10101', grade: 1, cls: 1, num: 1, name: '가학생' }], { students: prev, counsels: [] });
    expect(m.students[0].extra).toEqual({ '희망 진로': '의사', '추가 열 13': '' });
  });
  it('읽지 못한 줄이 있으면 담임 저장(넣기·고치기·상담)을 막는다', () => {
    const item = { id: 'x', name: 'x', eTag: 'e' } as IDriveItem;
    expect(() => detailSaveCheck({ state: 'ok', students: [], counsels: [], item, warnings: [], unread: 2 })).toThrow(DETAIL_UNREAD_STOP(2));
    expect(() => detailSaveCheck({ state: 'denied' })).toThrow('권한');
    expect(detailSaveCheck({ state: 'none' })).toEqual({ state: 'none' });
    expect(detailSaveCheck({ state: 'ok', students: [], counsels: [], item, warnings: [], unread: 0 }).state).toBe('ok');
  });

  /** 가짜 드라이브: 경로 → 파일 내용 */
  function store(files: { [p: string]: ArrayBuffer }): Graph {
    return {
      getItemByPath: async (_d: string, p: string) => (files[p] ? ({ id: p, name: p.split('/').pop(), eTag: 'e1' } as IDriveItem) : undefined),
      downloadItem: async (it: IDriveItem) => files[it.id],
      call: async (_m: string, url: string, body: ArrayBuffer) => {
        const id = decodeURIComponent(/items\/(.+)\/content/.exec(url)![1]);
        files[id] = body;
        return { id, name: id, eTag: 'e2' };
      }
    } as unknown as Graph;
  }
  it('같은 학번·이름이 두 번 있는 반 파일은 unread로 잡혀 저장이 막힌다', async () => {
    const dup = rows.concat([['1', '1', '2', '나학생', '10102', '', '', '', '', '', '', '', '']]);
    const files: { [p: string]: ArrayBuffer } = {};
    const g = store(files);
    const buf = await textWorkbook([{ name: '학생', rows: dup }]);
    (g as unknown as { getItemByPath: unknown }).getItemByPath = async (_d: string, p: string) => {
      if (!files[p]) files[p] = buf;
      return { id: p, name: p, eTag: 'e1' } as IDriveItem;
    };
    const r = await readDetail(g, { driveId: 'd', path: 'S' }, 2026, 1, 1);
    expect(r.state === 'ok' && r.unread).toBe(1);
    expect(() => detailSaveCheck(r)).toThrow('읽지 못하는 줄이 1줄');
  });
  it('상담 시트 머리글을 못 찾으면 그 줄도 읽지 못한 줄로 세어 상담 기록이 지워지지 않게 한다', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    const g = store(files);
    const buf = await textWorkbook([
      { name: '학생', rows: rows.slice(0, 2) },
      { name: '상담', rows: [['언제', '누구', '무엇'], ['2026-05-01', '10101', '진로 상담']] }
    ]);
    (g as unknown as { getItemByPath: unknown }).getItemByPath = async (_d: string, p: string) => {
      if (!files[p]) files[p] = buf;
      return { id: p, name: p, eTag: 'e1' } as IDriveItem;
    };
    const r = await readDetail(g, { driveId: 'd', path: 'S' }, 2026, 1, 1);
    expect(r.state === 'ok' && r.unread).toBe(1);
  });
  it('저장하고 다시 읽어도 덧붙인 열이 남는다(readDetail → saveDetail → readDetail)', async () => {
    const files: { [p: string]: ArrayBuffer } = {};
    const g = store(files);
    const first = await textWorkbook([{ name: '학생', rows }]);
    (g as unknown as { getItemByPath: unknown }).getItemByPath = async (_d: string, p: string) => {
      if (!files[p]) files[p] = first;
      return { id: p, name: p, eTag: 'e1' } as IDriveItem;
    };
    const loc = { driveId: 'd', path: 'S' };
    const r1 = await readDetail(g, loc, 2026, 1, 1);
    if (r1.state !== 'ok') throw new Error('읽기 실패');
    const changed = r1.students.map((s) => (s.num === 1 ? { ...s, phone: '010-0000-0000' } : s));
    await saveDetail(g, loc, 2026, 1, 1, changed, r1.counsels, r1.item);
    const r2 = await readDetail(g, loc, 2026, 1, 1);
    if (r2.state !== 'ok') throw new Error('다시 읽기 실패');
    expect(r2.unread).toBe(0);
    expect(r2.students[0].phone).toBe('010-0000-0000');
    expect(r2.students[0].extra).toEqual({ '희망 진로': '의사', '추가 열 13': '' });
    expect(r2.students[1].extra).toEqual({ '희망 진로': '', '추가 열 13': '메모칸' });
  });
});

describe('C-3 세특 부탁 기록은 보낸 때 내용 그대로', () => {
  const item = (id: string, name: string, subject: string): { id: string; name: string; date: string; kind: string; periods: { subject: string }[] } => ({
    id,
    name,
    date: '2026-06-01',
    kind: '전출',
    periods: [{ subject }]
  });
  const base = {
    sig: 'A',
    grade: 1,
    cls: 1,
    kind: '전출',
    due: '2026-06-10',
    from: { name: '가담임', email: 'ga@school.test' },
    students: [{ id: '10101', name: '가학생', date: '2026-06-01' }],
    targets: [{ name: '물리샘', email: 'p@school.test', shared: 0, items: [item('10101', '가학생', '물리')] }]
  };
  it('사본은 원본과 떨어져 있어 나중에 화면 값을 바꿔도 그대로', () => {
    const live = JSON.parse(JSON.stringify(base));
    const snap = askSnapshot(live);
    live.due = '2026-12-31';
    live.students[0].name = '다른학생';
    live.targets[0].items[0].periods[0].subject = '화학';
    const asks = asksFromSnapshot(snap, new Date(2026, 5, 2, 9, 0, 0), () => 'abcd');
    expect(asks).toHaveLength(1);
    expect(asks[0].due).toBe('2026-06-10');
    expect(asks[0].student).toEqual({ id: '10101', name: '가학생' });
    expect(asks[0].to).toEqual([{ name: '물리샘', email: 'p@school.test', subjects: ['물리'] }]);
  });
  it('같은 내용으로 더 보낸 분은 받는 분만 더하고, 다른 내용이면 새 것으로', () => {
    const a = askSnapshot(base);
    const more = askSnapshot({ ...base, targets: [{ name: '수학샘', email: 'm@school.test', shared: 0, items: [item('10101', '가학생', '수학')] }] });
    const j = joinAskSnapshot(a, more);
    expect(j.targets.map((t) => t.email)).toEqual(['p@school.test', 'm@school.test']);
    expect(joinAskSnapshot(j, more).targets).toHaveLength(2);
    const other = askSnapshot({ ...base, sig: 'B', due: '2026-07-01' });
    expect(joinAskSnapshot(j, other)).toBe(other);
  });
  it('같은 이름 선생님께 함께 간 분은 기록하지 않는다', () => {
    const snap = askSnapshot({ ...base, targets: base.targets.concat([{ name: '같은샘', email: 's@school.test', shared: 2, items: [item('10101', '가학생', '국어')] }]) });
    const asks = asksFromSnapshot(snap, new Date(2026, 5, 2), () => 'abcd');
    expect(asks[0].to.map((t) => t.email)).toEqual(['p@school.test']);
  });
});

describe('U-1 미리 보기에서 다른 반으로 옮기면 학생도 새 반 명단으로', () => {
  const it0 = (students: IStudent[], extra: Partial<IPlanItem> = {}): IPlanItem => ({
    id: 'i',
    source: 'x.hwp',
    fileName: 'x.hwp',
    data: new ArrayBuffer(1),
    grade: 1,
    cls: 1,
    students,
    reason: 'id',
    ...extra
  });
  it('원래 반 학생은 빼고, 되돌리면 다시 붙는다', () => {
    const a = it0([studs[0], studs[1]]);
    const moved = moveItemToClass(a, { grade: 1, cls: 2 }, studs);
    expect(moved.grade).toBe(1);
    expect(moved.cls).toBe(2);
    expect(moved.students).toEqual([]);
    expect(moved.note).toContain('다른 반 학생 2명');
    const back = moveItemToClass(moved, { grade: 1, cls: 1 }, studs);
    expect(back.students).toEqual([studs[0], studs[1]]);
    expect(back.note).toBeUndefined();
  });
  it('새 반에 같은 이름 학생이 한 명이면 그 학생으로 맞춘다', () => {
    const moved = moveItemToClass(it0([studs[4]]), { grade: 1, cls: 2 }, studs);
    expect(moved.students).toEqual([studs[3]]);
    expect(moved.note).toBeUndefined();
  });
  it('학생이 없게 되면 파일 이름으로 새 반 명단에서 한 번 더 찾는다', () => {
    const moved = moveItemToClass(it0([studs[0]], { fileName: '다학생 보고서.hwp', source: '다학생 보고서.hwp' }), { grade: 1, cls: 2 }, studs);
    expect(moved.students).toEqual([studs[2]]);
  });
  it('반 미정으로 빼도 처음 학생은 지키고 올리지 않는다', () => {
    const moved = moveItemToClass(it0([studs[0]]), undefined, studs);
    expect(moved.grade).toBeUndefined();
    expect(moved.students).toEqual([studs[0]]);
  });
  it('엑셀에서 떼어 낸 파일을 옮기면 파일 안에 원래 반 정보가 있다고 알린다', () => {
    const moved = moveItemToClass(it0([studs[0]], { reason: 'excel' }), { grade: 1, cls: 2 }, studs);
    expect(moved.note).toContain('엑셀에서');
  });
  it('저장할 때도 이 반 학생만 참여기록에 적는다(옛 항목·직접 만든 항목 방어)', async () => {
    const added: (string | number)[][][] = [];
    const g = {
      getItemByPath: async (_d: string, p: string) => (p.endsWith('참여기록.xlsx') ? { id: 'log', name: 'log', webUrl: 'u' } : undefined),
      listChildren: async () => [],
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'folder' }),
      upload: async (_d: string, p: string, data: ArrayBuffer) => ({ id: p, name: p.split('/').pop(), webUrl: 'u', size: data.byteLength }),
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'],
      addTableColumn: async () => undefined,
      call: async () => ({ value: [] }),
      addTableRows: async (_d: string, _i: string, _t: string, rows: (string | number)[][]) => {
        added.push(rows);
      }
    } as unknown as Graph;
    const item = it0([studs[0], studs[2]], { grade: 1, cls: 2 });
    const r = await runPlan([item], { graph: g, driveId: 'd', rootFolder: 'R', year: 2026, activity: '독서', homerooms: hrs, me: me('me@school.test'), onLog: () => undefined });
    expect(added[0].map((x) => x[0])).toEqual(['10201']);
    expect(r[0].students.join()).not.toContain('가학생');
  });
});

describe('U-2 참여기록에 줄을 더할 때 수식이 되지 않게', () => {
  it('=·+·-·@로 시작하는 글자는 앞에 작은따옴표, 숫자·보통 글자는 그대로', () => {
    expect(excelTextValue('=HYPERLINK("http://evil.test","x")')).toBe(`'=HYPERLINK("http://evil.test","x")`);
    expect(excelTextValue('+1')).toBe("'+1");
    expect(excelTextValue('-없음')).toBe("'-없음");
    expect(excelTextValue('@SUM(A1)')).toBe("'@SUM(A1)");
    expect(excelTextValue('\t=1')).toBe("'\t=1");
    expect(excelTextValue('보고서.hwp')).toBe('보고서.hwp');
    expect(excelTextValue(10101)).toBe(10101);
    expect(excelTextValue('')).toBe('');
  });
  it('Graph로 더하는 줄: 파일 이름·활동명·비고는 글자로, 링크 칸만 앱이 만든 HYPERLINK 수식', async () => {
    const added: (string | number)[][][] = [];
    const g = {
      getItemByPath: async (_d: string, p: string) => (p.endsWith('참여기록.xlsx') ? { id: 'log', name: 'log', webUrl: 'u' } : undefined),
      listChildren: async () => [],
      ensureFolder: async (_d: string, p: string) => ({ id: p, name: p, webUrl: 'folder' }),
      upload: async (_d: string, p: string, data: ArrayBuffer) => ({ id: p, name: p.split('/').pop(), webUrl: 'https://x.test/f', size: data.byteLength }),
      tableColumns: async () => ['학번', '이름', '활동명', '제출일시', '담당 교사', '파일 이름', '파일 링크', '활동 설명', '생기부 영역', '비고', '제출 상태'],
      addTableColumn: async () => undefined,
      call: async () => ({ value: [] }),
      addTableRows: async (_d: string, _i: string, _t: string, rows: (string | number)[][]) => {
        added.push(rows);
      }
    } as unknown as Graph;
    const item: IPlanItem = { id: 'i', source: 's', fileName: '=1+2.hwp', data: new ArrayBuffer(1), grade: 1, cls: 1, students: [studs[0]], reason: 'id' };
    await runPlan([item], {
      graph: g,
      driveId: 'd',
      rootFolder: 'R',
      year: 2026,
      activity: '+활동',
      meta: { remark: '@비고', description: '-설명' },
      homerooms: hrs,
      me: me('me@school.test'),
      onLog: () => undefined
    });
    const row = added[0][0];
    // U-11(2회차): 파일 이름에 학번·이름이 없으면 _학번이 붙는다
    expect(row[5]).toBe("'=1+2_10101.hwp");
    expect(row[2]).toBe("'+활동");
    expect(row[7]).toBe("'-설명");
    expect(row[9]).toBe("'@비고");
    expect(String(row[6])).toMatch(/^=HYPERLINK\("https:\/\/x\.test\/f"/);
    // 수식으로 시작하는 칸은 링크 칸 하나뿐
    expect(row.filter((v) => typeof v === 'string' && /^[=+\-@]/.test(v))).toHaveLength(1);
  });
});
