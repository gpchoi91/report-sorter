/**
 * @jest-environment jsdom
 */
/* eslint-disable @typescript-eslint/no-explicit-any */
/**
 * 새 학년도 한 번에 바꾸기의 이어지는 흐름(3회차 R3B): 진짜 화면·앱 읽기·Graph 호출에 메모리 드라이브를 물려
 * 바꾸기 → 되돌리기 → 다시 바꾸기, 연결 끊김 → 같은 파일 다시, 번호가 바뀐 확정 명단에서
 * 재학생의 사진·센스쿨 계정·동아리가 그 학생을 따라가는지 본다. 이름·계정은 지어낸 값, 학교 시스템에는 닿지 않는다.
 */
// exceljs 가 쓰는 uuid 는 ESM 이라 jest 에서 못 읽는다 → 가짜로 대체(myClassEdge.test.ts와 같음)
jest.mock('uuid', () => ({ v4: () => `u${Math.random().toString(16).slice(2)}` }));
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act as legacyAct } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { DEFAULT_CONFIG, IAppConfig, IAppData, loadAppData } from '../services/config';
import { Graph } from '../services/graph';
import { loadExcelJS } from '../services/excelSplit';
import { clubMemberBook, readClubs, readDetail, saveDetail, textWorkbook } from '../services/myClassStore';
import { studentClubRoster } from '../services/clubRoster';
import { toStudentId } from '../services/classify';
import { historyOf, nyTiming } from '../services/newYearApply';
import { carryState, loadCarry } from '../services/photoCarry';
import { loadPhotoItems, mapPhotos, photoFor, photoYearOf, rosterCheckOf } from '../services/studentPhotos';
import { NewYearTab } from './AdminNewYear';

jest.setTimeout(120000);
Object.assign(global, { TextEncoder: (global as any).TextEncoder || TE, TextDecoder: (global as any).TextDecoder || TD });
const act: typeof legacyAct = (React as unknown as { act?: typeof legacyAct }).act || legacyAct;
/** Buffer 등을 시험 환경(jsdom)의 ArrayBuffer로 */
const plain = (b: any): ArrayBuffer => {
  const from = b.buffer ? new Uint8Array(b.buffer, b.byteOffset, b.byteLength) : new Uint8Array(b);
  const out = new Uint8Array(new ArrayBuffer(from.length));
  out.set(from);
  return out.buffer as ArrayBuffer;
};
const bytes = (s: string): ArrayBuffer => plain(new TE().encode(s));
const textOf = (b: any): string => new TD().decode(new Uint8Array(b));

// ---- 시계: 날마다 다른 때에 앱을 연다
const RealDate = Date;
const started = RealDate.now();
let clock = started;
const now = (): number => clock + (RealDate.now() - started);
const MovedDate = new Proxy(RealDate, {
  construct: (T: any, a: any[]) => (a.length ? new T(...a) : new T(now())),
  get: (T: any, k: string | symbol) => (k === 'now' ? now : T[k])
});
const at = (day: string): void => {
  clock = RealDate.parse(`${day}T01:00:00Z`) - (RealDate.now() - started);
};

// ---- 메모리 드라이브: 앱이 쓰는 Graph 주소만 흉내 낸다
interface IItem {
  id: string;
  name: string;
  parent?: string;
  folder?: boolean;
  buf?: ArrayBuffer;
  ver: number;
  at: string;
  wb?: any;
  dirty?: boolean;
}
const colNo = (s: string): number => s.split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
const colText = (n: number): string => (n > 26 ? colText(Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + ((n - 1) % 26));

class Drive {
  public items: { [id: string]: IItem } = { root: { id: 'root', name: '', folder: true, ver: 1, at: '' } };
  /** 참이면 그 요청부터 연결이 끊긴다(다시 이을 때까지) */
  public cut: ((method: string, url: string) => boolean) | undefined;
  private down = false;
  private n = 0;
  public online(): void {
    this.cut = undefined;
    this.down = false;
  }
  public kids(id: string): IItem[] {
    return Object.keys(this.items).map((k) => this.items[k]).filter((x) => x.parent === id);
  }
  public find(from: string, path: string): IItem | undefined {
    return path.split('/').filter((p) => p).reduce((c: IItem | undefined, p) => c && this.kids(c.id).filter((x) => x.name === p)[0], this.items[from]);
  }
  private add(parent: string, name: string, more: Partial<IItem>): IItem {
    const it: IItem = { id: `i${++this.n}`, name, parent, ver: 1, at: new Date().toISOString(), ...more };
    this.items[it.id] = it;
    return it;
  }
  public dir(from: string, path: string): IItem {
    return path.split('/').filter((p) => p).reduce((c, p) => this.kids(c.id).filter((x) => x.name === p)[0] || this.add(c.id, p, { folder: true }), this.items[from]);
  }
  public put(path: string, buf: ArrayBuffer, from: string = 'root', rename: boolean = false): IItem {
    const cut = path.lastIndexOf('/');
    const dir = this.dir(from, path.slice(0, Math.max(0, cut)));
    let name = path.slice(cut + 1);
    const old = this.kids(dir.id).filter((x) => x.name === name)[0];
    if (old && !rename) return this.write(old, buf);
    for (let i = 1; this.kids(dir.id).some((x) => x.name === name); i++) name = path.slice(cut + 1).replace(/(\.[^.]*)$/, ` ${i}$1`);
    return this.add(dir.id, name, { buf });
  }
  private write(it: IItem, buf: ArrayBuffer): IItem {
    return Object.assign(it, { buf, wb: undefined, dirty: false, ver: it.ver + 1, at: new Date().toISOString() });
  }
  public async book(it: IItem): Promise<any> {
    if (!it.wb) {
      const E: any = await loadExcelJS();
      const wb = new E.Workbook();
      await wb.xlsx.load(it.buf);
      Object.assign(it, { wb });
    }
    return it.wb;
  }
  public async content(it: IItem): Promise<ArrayBuffer> {
    if (it.dirty) Object.assign(it, { buf: plain(await it.wb.xlsx.writeBuffer()), wb: undefined, dirty: false });
    return it.buf!.slice(0);
  }
  private pathOf(it?: IItem): string {
    return it && it.parent ? `${this.pathOf(this.items[it.parent])}/${it.name}` : '';
  }
  private view(it: IItem): unknown {
    return {
      id: it.id,
      name: it.name,
      webUrl: `https://x.test/${it.id}`,
      eTag: `"${it.id},${it.ver}"`,
      size: it.buf ? it.buf.byteLength : 0,
      lastModifiedDateTime: it.at,
      parentReference: { driveId: 'D', id: it.parent, path: `/drives/D/root:${this.pathOf(this.items[it.parent || ''])}` },
      ...(it.folder ? { folder: { childCount: this.kids(it.id).length } } : { file: { mimeType: /jpg$/.test(it.name) ? 'image/jpeg' : 'x' } })
    };
  }
  public fetch = async (address: string, init: any = {}): Promise<any> => {
    const method = String(init.method || 'GET');
    const url = decodeURIComponent(address).replace('https://graph.microsoft.com/v1.0', '');
    if (this.cut && this.cut(method, url)) this.down = true;
    if (this.down) throw new TypeError('끊김');
    const [status, body] = await this.answer(method, url, init);
    const file = method === 'GET' && /\/content$/.test(url.split('?')[0]);
    return {
      ok: status < 400,
      status,
      statusText: '',
      headers: { get: (h: string) => (/content-type/i.test(h) ? (file && status < 400 ? 'application/octet-stream' : 'application/json') : undefined) },
      json: async () => (status < 400 ? body : { error: { code: 'x', message: `가짜 ${status} ${url}` } }),
      arrayBuffer: async () => body
    };
  };
  private async answer(method: string, url: string, init: any): Promise<[number, any?]> {
    const [path, query = ''] = url.split('?');
    if (path === '/me') return [200, { id: 'me', displayName: '최관리', mail: 'boss@x.kr', userPrincipalName: 'boss@x.kr' }];
    if (/^\/sites\//.test(path)) return [200, { id: /\/drive$/.test(path) ? 'D' : 'S' }];
    const m = /^\/drives\/D\/(?:root|items\/([^/:]+))(?::\/([^:]*)(?::(\/.*))?|(\/.*))?$/.exec(path);
    if (!m) return [404];
    const from = m[1] || 'root';
    const rel = m[2] || '';
    const rest = m[3] || m[4] || '';
    const it = this.items[from] && this.find(from, rel);
    if (rest === '/content' && method === 'PUT') {
      const buf = typeof init.body === 'string' ? bytes(init.body) : plain(init.body);
      if (rel) return [201, this.view(this.put(rel, buf, from, /conflictBehavior=rename/.test(query)))];
      const want = init.headers && init.headers['If-Match'];
      if (!it) return [404];
      return want && want !== (this.view(it) as any).eTag ? [412] : [200, this.view(this.write(it, buf))];
    }
    if (!it) return [404];
    if (rest === '/content') return [200, await this.content(it)];
    if (rest === '') return [200, this.view(it)];
    if (rest === '/children') return method === 'GET' ? [200, { value: this.kids(it.id).map((k) => this.view(k)) }] : [201, this.view(this.dir(it.id, JSON.parse(init.body).name))];
    if (/Session$/.test(rest)) return [200, { id: 'sess' }];
    if (rest === '/workbook/worksheets') return [200, { value: (await this.book(it)).worksheets.map((w: any) => ({ id: w.name, name: w.name })) }];
    const w = /^\/workbook\/worksheets\/([^/]+)\/(.*)$/.exec(rest);
    const ws = w && (await this.book(it)).getWorksheet(w[1]);
    if (!w || !ws) return [404];
    if (w[2] === 'protection') return [200, { protected: false }];
    if (/^usedRange/.test(w[2])) {
      const values: any[][] = [];
      for (let r = 1; r <= ws.rowCount; r++) {
        const row: any[] = [];
        for (let c = 1; c <= ws.columnCount; c++) row.push(ws.getCell(r, c).value || '');
        values.push(row);
      }
      while (values.length && values[values.length - 1].every((v) => v === '')) values.pop();
      return [200, { address: `${ws.name}!A1:${colText(ws.columnCount)}${values.length}`, values, formulas: values }];
    }
    const a = /^range\(address='([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?'\)(\/clear)?$/.exec(w[2]);
    if (!a) return [404];
    if (method === 'GET') return [200, { numberFormat: [] }];
    if (a[5]) {
      for (let r = Number(a[2]); r <= Number(a[4]); r++) for (let c = colNo(a[1]); c <= colNo(a[3]); c++) ws.getCell(r, c).value = null;
    } else {
      JSON.parse(init.body).values.forEach((row: any[], i: number) =>
        row.forEach((v, k) => (ws.getCell(Number(a[2]) + i, colNo(a[1]) + k).value = typeof v === 'string' ? v.replace(/^'/, '') || null : v))
      );
    }
    Object.assign(it, { dirty: true, ver: it.ver + 1, at: new Date().toISOString() });
    return [200, {}];
  }
}

// ---- 학교: 학년마다 두 반 네 명씩. 사람(p0…)은 학년도가 바뀌어도 그대로
interface IRow {
  p: string;
  name: string;
  id: string;
}
interface ISchool {
  year: number;
  rows: IRow[];
}
const SYL = '가나다라마바사아자차카타파하'.split('');
const person = (k: number): { p: string; name: string } => ({ p: `p${k}`, name: `${'김이박최정강조윤'.charAt(k % 8)}${SYL[Math.floor(k / 8)]}${SYL[(k * 5 + 3) % 14]}` });
const place = (grade: number, l: { p: string; name: string }[]): IRow[] => l.map((x, i) => ({ ...x, id: `${grade}0${Math.floor(i / 4) + 1}0${(i % 4) + 1}` }));
const people = (a: number): { p: string; name: string }[] => [0, 1, 2, 3, 4, 5, 6, 7].map((i) => person(a + i));
const S26: ISchool = { year: 2026, rows: place(1, people(0)).concat(place(2, people(8)), place(3, people(16))) };
/** 진급: 반·번호가 섞이고 새 1학년이 들어온다 */
const up = (grade: number): IRow[] => {
  const l = S26.rows.filter((r) => r.id.charAt(0) === String(grade - 1));
  return place(grade, l.map((_, i) => l[(i * 3 + 1) % l.length]));
};
const S27: ISchool = { year: 2027, rows: place(1, people(24)).concat(up(2), up(3)) };
/** 확정 명단: 2학년 1반 네 명의 번호가 서로 바뀜 */
const FINAL: ISchool = {
  year: 2027,
  rows: S27.rows.map((r) => (r.id.slice(0, 3) === '201' ? { ...r, id: `2010${(Number(r.id.slice(4)) % 4) + 1}` } : r))
};
const idIn = (s: ISchool, p: string): string => (s.rows.filter((r) => r.p === p)[0] || { id: '' }).id;
const mailIn = (s: ISchool, id: string): string => `${s.year % 100}_${id}@x.kr`;
const clubIn26 = (p: string): string => (Number(p.slice(1)) % 2 ? '독서부' : '축구부');
const cells = (id: string): string[] => [id, id.charAt(0), String(Number(id.slice(1, 3))), String(Number(id.slice(3)))];

const cfg: IAppConfig = { ...DEFAULT_CONFIG, siteUrl: 'https://x.test/sites/a', settingsParentUrl: '', enrollFileUrl: '', feedbackEmail: 'boss@x.kr', feedbackName: '최관리' };
const ROSTER = cfg.rosterFilePath;
const DIR = ROSTER.slice(0, ROSTER.lastIndexOf('/'));
const PHOTOS = `${DIR.split('/')[0]}/02. 학생 사진`;
const CLASS_DIR = `${cfg.rootFolder}/00. 앱 설정/우리 반`;
const enrollRows = (s: ISchool): string[][] => [
  ['학년도', '학기', '학년', '반', '번호', '성명', '개설강의실', '과목'],
  ...s.rows.map((r) => [String(s.year), '1', ...cells(r.id).slice(1), r.name, 'A101', '국어'])
];

let drive: Drive;
let graph: Graph;
let data: IAppData;
let root: Root | undefined;
let box: HTMLDivElement;

const wait = async (n: number = 30): Promise<void> => {
  for (let i = 0; i < n; i++)
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 3));
    });
};
const shown = (): string => document.body.textContent || '';
const until = async (ok: () => boolean, what: string): Promise<void> => {
  for (let i = 0; i < 2000; i++) {
    if (ok()) return;
    await wait(1);
  }
  throw new Error(`안 됨: ${what} // ${shown().slice(-1500)}`);
};
const Host = (p: { init: IAppData }): React.ReactElement => {
  const [d, setD] = React.useState(p.init);
  data = d;
  return <NewYearTab data={d} graph={graph} config={cfg} onSettings={(s) => setD((o) => ({ ...o, settings: s }))} />;
};
const close = (): void => {
  if (root) act(() => root!.unmount());
  root = undefined;
  document.body.innerHTML = '';
};
/** 앱을 닫았다 새로 열어 이 화면으로 온다 */
const open = async (): Promise<void> => {
  close();
  drive.online();
  clock += 60 * 60 * 1000;
  graph = new Graph({ getToken: async () => 't' } as any, { maxRetry: 0, throttleRetry: 0 } as any);
  data = await loadAppData(graph, cfg);
  expect(data.rosterError).toBeUndefined();
  box = document.createElement('div');
  document.body.appendChild(box);
  root = createRoot(box);
  act(() => root!.render(<Host init={data} />));
  await wait();
};
const buttons = (text: string, where: ParentNode = document): HTMLButtonElement[] =>
  (Array.from(where.querySelectorAll('button')) as HTMLButtonElement[]).filter((b) => (b.textContent || '').indexOf(text) >= 0 && !b.disabled);
const dialog = (): Element | null => document.querySelector('.ms-Dialog-main');
/** 단추 → 확인 창에 글자 적기 → 확인 창 단추 */
const confirm = async (button: string, typed: string, ok: string, done: () => boolean, before?: () => void): Promise<void> => {
  await until(() => !dialog() && buttons(button).length > 0, `${button} 단추`);
  act(() => buttons(button)[0].click());
  await until(() => !!dialog() && !!dialog()!.querySelector('input'), '확인 창');
  act(() => {
    const el = dialog()!.querySelector('input')!;
    Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(el, typed);
    el.dispatchEvent(new Event('input', { bubbles: true }));
  });
  if (before) before();
  act(() => buttons(ok, dialog()!)[0].click());
  await until(() => !dialog() && done() && !document.querySelector('.ms-Spinner'), `${button} 끝`);
  await wait();
};

/** 새 명단(MS 계정은 비움)과 수강을 올린다. 지난 학번 칸에는 prev의 학번 */
const upload = async (s: ISchool, prev: ISchool, enroll: boolean = true): Promise<void> => {
  const head = ['학번', '학년', '반', '번호', '이름', 'MS 계정', '지난 학번'];
  const books = [
    { name: '학생.xlsx', sheets: [{ name: '학생', rows: [head, ...s.rows.map((r) => [...cells(r.id), r.name, '', idIn(prev, r.p)])] }] },
    { name: '수강.xlsx', sheets: [{ name: '수강', rows: enrollRows(s) }] }
  ];
  const files: unknown[] = [];
  for (const b of books.slice(0, enroll ? 2 : 1)) {
    const buf = plain(await textWorkbook(b.sheets));
    files.push({ name: b.name, size: buf.byteLength, arrayBuffer: async () => buf });
  }
  const input = box.querySelector('input[type=file]')!;
  Object.defineProperty(input, 'files', { value: files, configurable: true });
  act(() => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await wait();
};
const APPLY = '2027학년도로 바꾸기';
const apply = async (before?: () => void): Promise<string> => {
  await confirm(APPLY, '2027', APPLY, () => /학년도로 바꿨습니다|바꾸지 못했습니다|시작하지 않았|다시 읽었으니/.test(shown()), before);
  return shown();
};
const undo = (): Promise<void> => confirm('바꾸기 전으로 되돌리기', '되돌리기', '되돌리기', () => historyOf(data.settings).some((h) => !!h.rolledBackAt));

/** 새로 연 앱에서 학생마다 '사진 주인 · 센스쿨 계정 · 동아리'(맞으면 빈 목록) */
const wrong = async (s: ISchool, club: (p: string) => string): Promise<string[]> => {
  await open();
  const year = photoYearOf(data)!;
  const index = mapPhotos(await loadPhotoItems(graph, data.rosterDriveId, year));
  const check = rosterCheckOf(data.students);
  const clubs = await readClubs(graph, data.settingsLoc, s.year, studentClubRoster(graph, cfg, data));
  return s.rows
    .map((r) => {
      const photo = photoFor(index, check, r.id, r.name);
      const st = data.students.filter((x) => toStudentId(x) === r.id && x.name === r.name)[0];
      const got = [
        photo ? textOf(drive.items[photo.id].buf) : '',
        (st && st.senAccount) || '',
        (clubs ? clubs.list : []).filter((c) => c.id === r.id && c.name === r.name).map((c) => c.club).join(',')
      ].join(' · ');
      const old = !!idIn(S26, r.p);
      const want = [old ? r.p : '', old ? `s${r.p}@sen.kr` : '', club(r.p)].join(' · ');
      return got === want ? '' : `${r.id} ${got} (맞음 ${want})`;
    })
    .filter((x) => x);
};
const none = (): string => '';
const club26 = async (): Promise<number> => {
  const c = await readClubs(graph, data.settingsLoc, 2026, null);
  return ((c && c.members) || []).filter((m) => S26.rows.some((r) => r.id === m.id && r.name === m.name && clubIn26(r.p) === m.club)).length;
};

beforeAll(() => {
  (global as any).Date = MovedDate;
  nyTiming.retryMs = [1];
  Element.prototype.scrollIntoView = () => undefined;
});
afterAll(() => {
  (global as any).Date = RealDate;
});
beforeEach(async () => {
  at('2026-12-10');
  drive = new Drive();
  (global as any).fetch = drive.fetch;
  const students = [
    ['학번', '학년', '반', '번호', '이름', 'MS 계정', '센스쿨 계정', '동아리', '비고'],
    ...S26.rows.map((r) => [...cells(r.id), r.name, mailIn(S26, r.id), `s${r.p}@sen.kr`, clubIn26(r.p), ''])
  ];
  const homerooms = [['학년', '반', '담임', '담임 이메일'], ['1', '1', '담일일', 't11@x.kr']];
  drive.put(ROSTER, plain(await textWorkbook([{ name: '반·담임', rows: homerooms }, { name: '학생', rows: students }, { name: '수강', rows: enrollRows(S26) }])));
  const course = [['학년도', '2026', '학기', '1'], ['학년', '블록', '이동반', '개설강의실', '과목', '교사'], ['1', 'A', '1', 'A101', '국어', '담일일']];
  drive.put(`${DIR}/대진고 선생님 통합 자료.xlsx`, plain(await textWorkbook([{ name: '담당 수업', rows: course }])));
  drive.dir('root', CLASS_DIR);
  S26.rows.forEach((r) => drive.put(`${PHOTOS}/2026/${r.id}_${r.name}.jpg`, bytes(r.p)));
});
afterEach(close);

describe('바꾸기 → 되돌리기 → 다시 바꾸기(R3B-1·3)', () => {
  // 5월: 바꾸기 기록을 되돌리면 달로는 새 학년도로 보이는 때. 지금 파일로 지난 학년도 명단임을 알아야 한다
  it.each(['2027-02-25', '2027-05-06'])('같은 창에서 그대로 이어 해도 사진·센스쿨 계정이 옮겨지고 지난 동아리는 새 학년도로 가지 않음(%s)', async (day) => {
    at(day);
    await open();
    await upload(S27, S26);
    expect(await apply()).toContain('재학생 사진 16장을 새 학번으로 옮겼습니다.');
    await undo();
    // 되돌린 결과는 '마지막으로 바꾼 것' 칸이 없어져도 보인다
    expect(buttons('바꾸기 전으로 되돌리기')).toHaveLength(0);
    expect(shown()).toContain('바꾸기 전 내용으로 되돌렸습니다');
    expect(shown()).toContain('앱을 닫았다 다시 열면 되돌린 명단이 보입니다.');
    await upload(S27, S26);
    expect(shown()).toContain('재학생 사진도 새 학번으로 함께 옮깁니다');
    await apply();
    expect(await wrong(S27, none)).toEqual([]);
    expect(await club26()).toBe(24);
  });

  it('사진을 못 옮긴 뒤 안내대로 앱을 새로 열어 되돌리고 다시 바꾸면 사진이 옮겨짐', async () => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    // 사진 폴더에 쓰지 못함
    const real = drive.fetch;
    (global as any).fetch = (u: string, i: any) => (i && i.method === 'PUT' && /학생 사진/.test(decodeURIComponent(u)) ? Promise.reject(new TypeError('끊김')) : real(u, i));
    const t = await apply();
    (global as any).fetch = real;
    expect(t).toContain('학년도로 바꿨습니다');
    expect(t).toMatch(/옮기지 못했습니다/);
    await open();
    await undo();
    await upload(S27, S26);
    expect(await apply()).toContain('재학생 사진 16장을 새 학번으로 옮겼습니다.');
    expect(await wrong(S27, none)).toEqual([]);
  });
});

describe('바꾸는 중 연결이 끊김 → 같은 파일 다시(R3B-2)', () => {
  /** '학생' 시트를 다 쓴 뒤 '수강' 시트를 쓰려는데 끊긴다(자동 복구도 못 함) */
  const cutAtEnroll = (): void => {
    drive.cut = (m, u) => m === 'PATCH' && /worksheets\/수강\/range/.test(u);
  };
  it.each(['같은 창', '새 창'])('%s에서 다시 올려 바꾸면 끊기지 않은 것과 같음', async (where) => {
    at('2027-02-25');
    // 앱에서 미리 넣어 둔 새 학년도 동아리 한 명
    const early = S27.rows.filter((r) => r.id === '30101')[0];
    drive.put(`${CLASS_DIR}/2027학년도/학생 동아리 편성.xlsx`, plain(await clubMemberBook([{ id: early.id, name: early.name, club: '과학반' }])));
    await open();
    await upload(S27, S26);
    expect(await apply(cutAtEnroll)).toContain('바꾸지 못했습니다');
    drive.online();
    // 끊긴 사이 새 명단 줄에 다른 선생님이 넣은 동아리도 남는다
    const roster = drive.find('root', ROSTER)!;
    const ws = (await drive.book(roster)).getWorksheet('학생');
    const late = S27.rows.filter((r) => r.id === '30102')[0];
    ws.eachRow((row: any) => {
      if (String(row.getCell(1).value) === late.id) row.getCell(8).value = '방송부';
    });
    Object.assign(roster, { dirty: true, ver: roster.ver + 1 });
    if (where === '새 창') await open();
    await upload(S27, S26);
    let t = await apply();
    // 같은 창은 끊겨서 파일을 다시 읽지 못했으므로 한 번은 다시 읽기만 한다
    if (/파일을 다시 읽었으니/.test(t)) t = await apply();
    expect(t).toContain('재학생 사진 16장을 새 학번으로 옮겼습니다.');
    expect(await wrong(S27, (p) => (p === early.p ? '과학반' : p === late.p ? '방송부' : ''))).toEqual([]);
    expect(await club26()).toBe(24);
    // 되돌리면 처음 명단
    await undo();
    expect(await wrong(S26, clubIn26)).toEqual([]);
  });

  it('앞 바꾸기의 보관본을 못 읽으면 바꾸기를 막고, 없어졌으면 알리고 할 수 있게 함', async () => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    await apply(cutAtEnroll);
    const backup = historyOf(data.settings)[0].backups[0].id;
    const real = drive.fetch;
    (global as any).fetch = (u: string, i: any) => (u.indexOf(`/items/${backup}/content`) >= 0 ? Promise.reject(new TypeError('끊김')) : real(u, i));
    await open();
    await upload(S27, S26);
    await until(() => /보관본을 읽지 못했습니다/.test(shown()), '막는 글');
    expect(buttons(APPLY)).toHaveLength(0);
    (global as any).fetch = real;
    // 다시 올리면 다시 읽는다
    await upload(S27, S26);
    await until(() => buttons(APPLY).length > 0, '바꾸기 단추');
    delete drive.items[backup];
    await open();
    await upload(S27, S26);
    await until(() => /보관본이 없어 반쯤 바뀐 지금 시트와 견줍니다/.test(shown()), '알리는 글');
    expect(buttons(APPLY)).toHaveLength(1);
  });

  it("다시 한 바꾸기가 쓰기 전에 멈춰도 '바꾸기 전으로 되돌리기'가 남고, 그 뒤 다시 하거나 되돌려도 맞음(R4A-1)", async () => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    await apply(cutAtEnroll);
    await open();
    await upload(S27, S26);
    // 보관본을 만든 뒤 새 학년도 동아리 대기 읽기만 잠깐 실패
    const real = drive.fetch;
    let backup = false;
    const t = await apply(() => {
      (global as any).fetch = (u: string, i: any) => {
        const url = decodeURIComponent(u);
        if (/\/보관\//.test(url) && i && i.method === 'PUT') backup = true;
        return backup && /worksheets\/학생\/usedRange/.test(url) ? Promise.reject(new TypeError('끊김')) : real(u, i);
      };
    });
    (global as any).fetch = real;
    expect(t).toContain('아무것도 바꾸지 않음');
    await open();
    expect(shown()).toContain('시작한 바꾸기가 끝나지 않았습니다');
    expect(buttons('바꾸기 전으로 되돌리기')).toHaveLength(1);
    await upload(S27, S26);
    expect(await apply()).toContain('재학생 사진 16장을 새 학번으로 옮겼습니다.');
    expect(await wrong(S27, none)).toEqual([]);
    await undo();
    expect(await wrong(S26, clubIn26)).toEqual([]);
  });

  it('새 창에서 되돌린 뒤 그대로 다시 올려도 같음', async () => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    await apply(cutAtEnroll);
    await open();
    expect(shown()).toContain('시작한 바꾸기가 끝나지 않았습니다');
    await undo();
    await upload(S27, S26);
    await apply();
    expect(await wrong(S27, none)).toEqual([]);
  });
});

it("바꾸는 동안 '끝나지 않은 앞 바꾸기'를 읽는다는 글이 나오지 않음(R7D-1)", async () => {
  at('2027-02-25');
  await open();
  await upload(S27, S26);
  const seen: string[] = [];
  // '학생' 시트를 쓰는 동안 화면이 다시 그려지도록 잠깐 기다리게 한다
  const real = drive.fetch;
  (global as any).fetch = async (u: string, i: any) => {
    if (i && i.method === 'PATCH' && /worksheets\/학생\/range/.test(decodeURIComponent(u))) await new Promise((resolve) => setTimeout(resolve, 60));
    return real(u, i);
  };
  const watch = new MutationObserver(() => seen.push(shown()));
  watch.observe(document.body, { childList: true, subtree: true, characterData: true });
  expect(await apply()).toContain('학년도로 바꿨습니다');
  watch.disconnect();
  // 바꾸는 중의 화면을 실제로 보았다
  expect(seen.some((t) => /'학생' 시트 바꾸는 중/.test(t))).toBe(true);
  expect(seen.some((t) => /끝나지 않은 앞 바꾸기의 보관본을 읽는 중/.test(t))).toBe(false);
});

describe('번호가 바뀐 확정 명단(R3B-1·5)', () => {
  it.each([
    ['같은 창', '지난해 학번', S26],
    ['새 창', '지난해 학번', S26],
    ['같은 창', "지금 '학생' 시트 학번", S27]
  ])('%s에서 지난 학번에 %s을 적어 올려도 사진·센스쿨 계정·동아리가 따라감', async (where, _what, prev) => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    await apply();
    // 번호가 바뀔 학생에게 새 학년도 동아리를 넣어 둔다
    const some = S27.rows.filter((r) => r.id === '20101')[0];
    await open();
    const ros = studentClubRoster(graph, cfg, data);
    await ros.write(await ros.read(), [{ id: some.id, name: some.name, club: '합창부' }]);
    if (where === '새 창') await open();
    else await wait();
    await upload(FINAL, prev as ISchool);
    expect(shown()).toContain('재학생 사진도 새 학번으로 함께 옮깁니다');
    expect(shown()).not.toContain('비워집니다. 올린 명단의');
    let t = await apply();
    if (/파일을 다시 읽었으니/.test(t)) t = await apply();
    expect(t).toContain('재학생 사진 4장을 새 학번으로 옮겼습니다.');
    expect(await wrong(FINAL, (p) => (p === some.p ? '합창부' : ''))).toEqual([]);
  });

  it('확인할 학생을 아직 확인하지 않고 번호가 바뀐 확정 명단을 올려도 확인 목록에 새 번호로 남음(R4A-2)', async () => {
    at('2027-02-25');
    await open();
    // 지난 학번을 모두 비운 임시 명단: 이름과 학년으로만 찾음
    await upload(S27, { year: 0, rows: [] });
    expect(await apply()).toContain('학생 16명은 이름과 학년으로만 찾아');
    await open();
    await upload(FINAL, S27);
    await until(() => /같은 학생인지 확인할 학생\s*4명/.test(shown()), '미리 보기 글');
    expect(await apply()).toContain('학생 4명은 이름과 학년으로만 찾아');
    const ask = async (): Promise<string[]> => {
      await open();
      const f = (await loadCarry(graph, 'D', 2027))!;
      const l = async (y: number): Promise<ReturnType<typeof mapPhotos>> => mapPhotos(await loadPhotoItems(graph, 'D', y));
      return carryState(f.pairs, await l(2026), await l(2027), rosterCheckOf(data.students)).ask.map((p) => `${textOf(drive.find('root', `${PHOTOS}/2026/${p.a}_${p.an}.jpg`)!.buf)} ${p.b}`).sort();
    };
    const old = (s: ISchool): string[] => s.rows.filter((r) => idIn(S26, r.p)).map((r) => `${r.p} ${r.id}`).sort();
    expect(await ask()).toEqual(old(FINAL));
    // 확정 명단을 되돌리면 임시 명단 번호로 그대로
    await undo();
    expect(await ask()).toEqual(old(S27));
  });
});

describe('생년월일·전화 없이 올린 확정 명단(R5B-1)', () => {
  /** 2-1 반 파일: 학생마다 생년월일·전화·비고·상담·출결에 그 사람(p…) 표시 */
  const fill = async (s: ISchool): Promise<void> => {
    const l = s.rows.filter((r) => r.id.slice(0, 3) === '201');
    const list = l.map((r) => ({ id: r.id, grade: 2, cls: 1, num: Number(r.id.slice(3)), name: r.name, birth: `2010.01.${10 + Number(r.p.slice(1))}.`, phone: r.p, note: `메모 ${r.p}` }));
    const counsels = l.map((r) => ({ date: '2027-03-03', id: r.id, name: r.name, kind: '진로', text: r.p, by: '담임' }));
    const others = [{ name: '출결', rows: [['학번', '이름', '내용'], ...l.map((r) => [r.id, r.name, r.p])] }];
    await saveDetail(graph, data.settingsLoc, 2027, 2, 1, list, counsels, undefined, { others });
  };
  /** 반 파일에 적힌 '사람: 학생 줄 학번·상담 학번·출결 학번' */
  const read = async (): Promise<string[]> => {
    const d = await readDetail(graph, data.settingsLoc, 2027, 2, 1);
    if (d.state !== 'ok') throw new Error(d.state);
    const att = (d.others || []).filter((x) => x.name === '출결')[0].rows.slice(1);
    return d.students
      .map((x) => {
        expect(x.birth).toBe(`2010.01.${10 + Number(x.phone!.slice(1))}.`);
        expect(x.note).toBe(`메모 ${x.phone}`);
        expect(x.num).toBe(Number(x.id.slice(3)));
        return `${x.phone}: ${x.id} ${d.counsels.filter((c) => c.text === x.phone).map((c) => c.id)} ${att.filter((r) => r[2] === x.phone).map((r) => r[0])}`;
      })
      .sort();
  };
  const want = (s: ISchool): string[] => s.rows.filter((r) => r.id.slice(0, 3) === '201').map((r) => `${r.p}: ${r.id} ${r.id} ${r.id}`).sort();

  it('번호가 서로 바뀐 학생의 전화·상담·출결이 새 번호로 가고, 되돌리면 예전 번호로 돌아온다', async () => {
    at('2027-02-25');
    await open();
    await upload(S27, S26);
    await apply();
    await open();
    await fill(S27);
    await upload(FINAL, S26, false);
    expect(shown()).toContain("지금 '수강' 시트에서 번호와 이름이 맞는 줄을 찾지 못한 학생이 4명 있습니다");
    expect(await apply()).toContain('번호가 바뀐 학생 4명의 우리 반 전화·상담·출결 기록도 바뀐 번호로 옮겼습니다.');
    expect(await read()).toEqual(want(FINAL));
    // 파일이 없던 반은 만들지 않는다
    expect((await readDetail(graph, data.settingsLoc, 2027, 2, 2)).state).toBe('none');
    await undo();
    expect(shown()).toContain('번호가 바뀐 학생 4명의 우리 반 전화·상담·출결 기록도 바뀐 번호로 옮겼습니다.');
    expect(await read()).toEqual(want(S27));
  });

  it('같은 반에 같은 이름 학생이 둘이면 그 둘은 옮기지 않고 알린다(다른 학생 기록과 섞이지 않게)', async () => {
    const twin = (s: ISchool): ISchool => {
      const l = S27.rows.filter((r) => r.id.slice(0, 3) === '201');
      return { ...s, rows: s.rows.map((r) => (r.p === l[1].p ? { ...r, name: l[0].name } : r)) };
    };
    at('2027-02-25');
    await open();
    await upload(twin(S27), S26);
    await apply();
    await open();
    await fill(twin(S27));
    await upload(twin(FINAL), S26, false);
    const t = await apply();
    expect(t).toContain('번호가 바뀐 학생 2명의 우리 반 전화·상담·출결 기록도 바뀐 번호로 옮겼습니다.');
    expect(t).toContain('번호나 반이 바뀐 학생 2명(바뀌기 전 학번 20101, 20102)은 같은 이름 학생이 있거나');
    expect(t).toContain('생년월일이나 전화번호를 함께 넣은 학생 명단을 한 번 더 올리면 새 번호로 옮겨집니다. 나머지는 담임 선생님께');
    const l = S27.rows.filter((r) => r.id.slice(0, 3) === '201').map((r) => r.p);
    const w = want(FINAL).filter((x) => l.slice(2).some((p) => x.indexOf(`${p}:`) === 0));
    expect(await read()).toEqual(want(S27).filter((x) => l.slice(0, 2).some((p) => x.indexOf(`${p}:`) === 0)).concat(w).sort());
  });
});
