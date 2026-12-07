import { DUTY_KINDS, DutyStore, REQUEST_HEADERS, ROSTER_HEADERS, dutyFileOf, sk } from './duty';
import { Graph } from './graph';

type Cell = string | number;

/** 지도별 엑셀 세 개를 흉내 내는 가짜 Graph(usedRange 읽기·range 쓰기만) */
function fakeGraph(files: { [name: string]: { [sheet: string]: Cell[][] } }): { graph: Graph; writes: { file: string; sheet: string; addr: string; values: Cell[][] }[] } {
  const writes: { file: string; sheet: string; addr: string; values: Cell[][] }[] = [];
  const idOf = (name: string): string => `id-${Object.keys(files).indexOf(name)}`;
  const nameOf = (id: string): string => Object.keys(files)[Number(id.slice(3))];
  const g = {
    childAt: async (_d: string, _f: string, name: string) => (files[name] ? { id: idOf(name), webUrl: `https://x/${name}` } : undefined),
    call: async (method: string, path: string, body?: { values: Cell[][] }) => {
      const m = /items\/([^/]+)\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(path)!;
      const file = nameOf(m[1]);
      const sheet = decodeURIComponent(m[2]);
      const rows = files[file][sheet];
      if (!rows) throw new Error('ItemNotFound');
      if (method === 'GET' && m[3].indexOf('usedRange') === 0) return { address: `'${sheet}'!A1:Z${rows.length}`, values: rows };
      if (method === 'GET') {
        const a = /address='([A-Z]+)(\d+)/.exec(m[3])!;
        const r = rows[Number(a[2]) - 1] || [];
        return { values: [[r[a[1].charCodeAt(0) - 65] || '']] };
      }
      if (method === 'PATCH') {
        const a = /address='([A-Z]+)(\d+)/.exec(m[3])!;
        writes.push({ file, sheet, addr: `${a[1]}${a[2]}`, values: body!.values });
        const r0 = Number(a[2]) - 1;
        const c0 = a[1].charCodeAt(0) - 65;
        body!.values.forEach((row, i) => {
          const tgt = rows[r0 + i] || (rows[r0 + i] = []);
          row.forEach((v, j) => (tgt[c0 + j] = v));
        });
        return {};
      }
      return {};
    }
  };
  return { graph: g as unknown as Graph, writes };
}

const roster = (kindName: string, lines: [number, string, string][]): Cell[][] => [ROSTER_HEADERS, ...lines.map(([serial, slot, name]) => [serial, '', kindName, slot, name, ''])];
const teachers = (names: string[]): Cell[][] => [['이름', '이메일', '횟수'], ...names.map((n) => [n, `${n}@x`, ''])];
const requests = (): Cell[][] => [REQUEST_HEADERS];

describe('DutyStore(지도별 엑셀 세 개)', () => {
  const [chapel, lunch, gate] = DUTY_KINDS;
  const make = (): ReturnType<typeof fakeGraph> =>
    fakeGraph({
      [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, [[46364, '감독 1', '김가']]), 선생님: teachers(['김가', '이나']), '변경 요청': requests() },
      [dutyFileOf(lunch)]: { 당번표: roster(lunch.name, [[46364, '지도 1', '박다']]), 선생님: teachers(['박다']), '변경 요청': requests() },
      [dutyFileOf(gate)]: { 당번표: roster(gate.name, [[46365, '정문', '최라']]), 선생님: teachers(['최라', '김가']), '변경 요청': requests() }
    });

  it('세 파일을 합쳐 읽고 지도별 엑셀 주소·선생님을 따로 가진다', async () => {
    const { graph } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    const b = (await s.load())!;
    expect(b.days.map((d) => d.date)).toEqual(['2026-12-08', '2026-12-09']);
    expect(b.days[0].cells[sk('chapel', '감독 1')]).toBe('김가');
    expect(b.days[0].cells[sk('lunch', '지도 1')]).toBe('박다');
    expect(b.files.gate!.webUrl).toContain(dutyFileOf(gate));
    expect(b.kindTeachers.chapel!.map((t) => t.name)).toEqual(['김가', '이나']);
    expect(b.kindTeachers.lunch!.map((t) => t.name)).toEqual(['박다']);
    expect(s.missing()).toEqual([]);
  });

  it('당번 칸 고치기는 그 지도 파일에만 쓴다', async () => {
    const { graph, writes } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.setCells({ '2026-12-08': { [sk('lunch', '지도 1')]: '정마' } });
    expect(writes.map((w) => w.file)).toEqual([dutyFileOf(lunch)]);
    expect(s.book!.days[0].cells[sk('lunch', '지도 1')]).toBe('정마');
    expect(s.book!.days[0].cells[sk('chapel', '감독 1')]).toBe('김가');
  });

  it('변경 요청·지도 선생님은 그 지도 파일로 간다', async () => {
    const { graph, writes } = make();
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    await s.addRequest({
      id: 'R1', at: '2026-12-07 10:00', kind: gate.name, date: '2026-12-09', slot: '정문', from: '최라', fromEmail: '', to: '', toEmail: '',
      swapDate: '', reason: '출장', status: '대기', by: '', byAt: '', answer: ''
    });
    expect(writes.pop()!.file).toBe(dutyFileOf(gate));
    expect(s.book!.requests.map((r) => r.id)).toEqual(['R1']);
    await s.writeKindTeachers(chapel, [{ name: '이나', email: '이나@x' }]);
    const w = writes.pop()!;
    expect(w.file).toBe(dutyFileOf(chapel));
    expect(s.book!.kindTeachers.chapel!.map((t) => t.name)).toEqual(['이나']);
  });

  it('없는 지도 파일은 missing으로 알려 주고 그 지도에 쓰면 오류', async () => {
    const { graph } = fakeGraph({
      [dutyFileOf(chapel)]: { 당번표: roster(chapel.name, []), 선생님: teachers([]), '변경 요청': requests() }
    });
    const s = new DutyStore(graph, { driveId: 'd', folderId: 'f' });
    await s.load();
    expect(s.missing().map((k) => k.key)).toEqual(['lunch', 'gate']);
    await expect(s.setCells({ '2026-12-08': { [sk('gate', '정문')]: '최라' } })).rejects.toThrow(dutyFileOf(gate));
  });
});
