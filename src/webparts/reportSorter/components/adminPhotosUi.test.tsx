/**
 * @jest-environment jsdom
 */
/**
 * 관리 › 학생 사진 화면 시험. 가짜 드라이브와 몇 바이트짜리 지어낸 사진만 쓴다. 이름·학번은 지어낸 값.
 */
jest.setTimeout(30000);
jest.mock('../services/photoUpload', () => {
  const real = jest.requireActual('../services/photoUpload');
  // jsdom은 그림을 열지 못하니 다듬기만 건너뛴다
  return { ...real, uploadPhotos: (g: unknown, d: unknown, y: unknown, j: unknown, i: unknown, o: object) => real.uploadPhotos(g, d, y, j, i, { ...o, tidy: async (x: ArrayBuffer) => x }) };
});
import * as React from 'react';
import { createRoot, Root } from 'react-dom/client';
import { act } from 'react-dom/test-utils';
import { TextDecoder as TD, TextEncoder as TE } from 'util';
import { Graph, GraphError } from '../services/graph';
import { IAppData } from '../services/config';
import { IStudent } from '../services/classify';
import { clearPhotoCache } from '../services/studentPhotos';
import { CARRY_FILE } from '../services/photoCarry';
import { checkGraphUrl, childPage } from '../services/graphRule.testkit';
import { AdminPhotos } from './AdminPhotos';


const g0 = globalThis as unknown as { TextEncoder?: unknown; TextDecoder?: unknown; IS_REACT_ACT_ENVIRONMENT?: boolean };
if (!g0.TextEncoder) g0.TextEncoder = TE;
if (!g0.TextDecoder) g0.TextDecoder = TD;
g0.IS_REACT_ACT_ENVIRONMENT = true;

const ROOT = '18. 대진고 편의 기능 설정 폴더(관계자 외 손대지 마시오)/02. 학생 사진';
const JPG = new Uint8Array([0xff, 0xd8, 1]).buffer;
const YEAR = 2026;

class Drive {
  public files: { [p: string]: { id: string; data: ArrayBuffer } } = {};
  public calls: string[] = [];
  public noRoot = false;
  private n = 0;
  public put(p: string, data: ArrayBuffer = JPG): void {
    this.files[p] = { id: this.files[p] ? this.files[p].id : `i${++this.n}`, data };
  }
  public names(y: number): string[] {
    const f = `${ROOT}/${y}/`;
    return Object.keys(this.files).filter((k) => k.indexOf(f) === 0).map((k) => k.slice(f.length)).sort();
  }
  public graph(): Graph {
    const at = (id: string): string => Object.keys(this.files).filter((k) => this.files[k].id === id)[0];
    return {
      getItemByPath: async (_d: string, p: string) => {
        if (this.files[p]) return { id: this.files[p].id, name: '' };
        if (this.noRoot && p.indexOf(ROOT) === 0) return undefined;
        if (/\.json$/.test(p)) return undefined;
        const y = Number(p.split('/').slice(-1)[0]);
        return { id: `F:${y || 0}`, name: String(y), folder: { childCount: this.names(y).length } };
      },
      ensureFolder: async (_d: string, p: string) => ({ id: `F:${p.split('/').slice(-1)[0]}` }),
      uploadIn: async (_d: string, f: string, name: string, data: ArrayBuffer) => {
        this.calls.push(`PUT ${name}`);
        this.put(`${ROOT}/${f.slice(2)}/${name}`, data);
        return { id: 'x' };
      },
      upload: async (_d: string, p: string, d: ArrayBuffer) => this.put(p, d),
      replaceContent: async (_d: string, id: string, d: ArrayBuffer) => {
        this.put(at(id), d);
        return { id };
      },
      download: async (_d: string, p: string) => {
        if (!this.files[p]) throw new GraphError(404, 'x', '없음');
        return new Uint8Array(new Uint8Array(this.files[p].data)).buffer;
      },
      call: async (m: string, u: string, b?: { name: string }) => {
        const kids = /items\/F:(\d+)\/children/.exec(u);
        if (kids) return childPage(u, this.names(Number(kids[1])).map((name) => ({ id: this.files[`${ROOT}/${kids[1]}/${name}`].id, name, file: {} })));
        checkGraphUrl(u);
        if (/\/thumbnails$/.test(u)) return { value: [] };
        const p = at(/items\/([^/?]+)/.exec(u)![1]);
        if (m === 'GET') return this.files[p].data;
        this.calls.push(`${m} ${p.split('/').slice(-1)[0]}`);
        const f = this.files[p];
        delete this.files[p];
        if (m === 'PATCH') this.files[`${p.slice(0, p.lastIndexOf('/'))}/${b!.name}`] = f;
        return undefined;
      }
    } as unknown as Graph;
  }
}

const yy = (y: number): string => String(y).slice(2);
const stu = (y: number, cls: number, num: number, name: string): IStudent => ({ grade: 1, cls, num, name, email: `${yy(y)}_1${String(cls).padStart(2, '0')}${String(num).padStart(2, '0')}@x.kr` });
const dataOf = (y: number = YEAR): IAppData =>
  ({
    me: { displayName: '관리자', mail: 'adm@school.kr' },
    settings: {},
    settingsLoc: { driveId: 'D', path: 'S' },
    rosterDriveId: 'D',
    homerooms: [],
    students: [stu(y, 4, 1, '한여름'), stu(y, 4, 2, '윤겨울'), stu(y, 4, 3, '서나래'), stu(y, 3, 5, '강하늘'), stu(y, 3, 6, '배누리')]
  }) as unknown as IAppData;

let host: HTMLDivElement;
let root: Root;
const flush = async (): Promise<void> => {
  for (let i = 0; i < 8; i++) await act(async () => new Promise((resolve) => setTimeout(resolve, 5)));
};
const show = async (d: Drive, data: IAppData = dataOf()): Promise<void> => {
  host = document.createElement('div');
  document.body.appendChild(host);
  root = createRoot(host);
  await act(async () => root.render(<AdminPhotos graph={d.graph()} data={data} />));
  await flush();
};
const text = (): string => String(document.body.textContent);
const btn = (t: string, nth: number = 0): HTMLButtonElement => {
  const l = Array.from(document.querySelectorAll('button')).filter((b) => String(b.textContent).indexOf(t) >= 0 || b.getAttribute('aria-label') === t);
  if (!l[nth]) throw new Error(`단추 없음: ${t} / ${text().slice(0, 400)}`);
  return l[nth];
};
const press = async (t: string, nth: number = 0): Promise<void> => {
  await act(async () => btn(t, nth).click());
  await flush();
};
const give = async (label: string, paths: string[]): Promise<void> => {
  const input = document.querySelector(`input[aria-label="${label}"]`) as HTMLInputElement;
  const files = paths.map((p) => {
    const f = new File([new Uint8Array(JPG)], p.split('/').slice(-1)[0]);
    Object.defineProperty(f, 'webkitRelativePath', { value: p.indexOf('/') > 0 ? p : '' });
    Object.defineProperty(f, 'arrayBuffer', { value: async () => JPG });
    return f;
  });
  Object.defineProperty(input, 'files', { value: files, configurable: true });
  await act(async () => {
    input.dispatchEvent(new Event('change', { bubbles: true }));
  });
  await flush();
};
const FILES = '학생 사진·압축 파일 고르기';
const FOLDER = '학생 사진 폴더 고르기';

beforeAll(() => {
  URL.createObjectURL = () => 'blob:x';
  URL.revokeObjectURL = () => undefined;
});
afterEach(async () => {
  await act(async () => root.unmount());
  host.remove();
  clearPhotoCache();
});

describe('관리 › 학생 사진', () => {
  it('반 폴더째 올리기: 번호와 이름이 붙은 사진을 그대로 맞춰 학번_이름으로 올린다', async () => {
    const d = new Drive();
    d.put(`${ROOT}/${YEAR}/10401.jpg`);
    await show(d);
    expect(text()).toContain('학생 5명 가운데 1명');
    await give(FOLDER, ['104/01한여름.jpg', '104/02윤겨울.jpg', '104/서나래(3).jpg', '104/16.jpg']);
    expect(text()).toContain('2장새로 올릴 사진');
    expect(text()).toContain('1명이미 사진이 있는 학생');
    expect(text()).toContain('16.jpg(이름 없는 사진)');
    expect(text()).not.toContain('고르지 않은 사진은');
    await press('3장 올리기');
    expect(text()).toContain('사진 3장을 올렸습니다.');
    expect(d.names(YEAR)).toEqual(['10401_한여름.jpg', '10402_윤겨울.jpg', '10403_서나래.jpg']);
    expect(text()).toContain('학생 5명 가운데 3명');
  });
  it('한 학년 261장을 올린 뒤에도 목록을 끝까지 읽어 보여 준다(200장이 넘어 두 쪽)', async () => {
    const d = new Drive();
    const data = dataOf();
    const A = '가나다라마바사아자차카타파하';
    data.students = Array.from({ length: 261 }, (_, i) => stu(YEAR, 1 + Math.floor(i / 27), 1 + (i % 27), `${A[i % 14]}${A[Math.floor(i / 14) % 14]}${A[Math.floor(i / 196)]}`));
    await show(d, data);
    const n2 = (n: number): string => String(n).padStart(2, '0');
    await give(FOLDER, data.students.map((s) => `2026대진고1학년/1${n2(s.cls)}/${n2(s.num)}${s.name}.jpg`));
    await press('261장 올리기');
    for (let i = 0; i < 20 && text().indexOf('올렸습니다') < 0; i++) await flush();
    expect(text()).toContain('사진 261장을 올렸습니다.');
    expect(text()).not.toContain('읽지 못했습니다');
    expect(text()).toContain('학생 261명 가운데 261명');
  });
  it('이미 있는 사진은 그대로 둘 수 있다', async () => {
    const d = new Drive();
    d.put(`${ROOT}/${YEAR}/10401.jpg`);
    await show(d);
    await give(FOLDER, ['104/01한여름.jpg', '104/02윤겨울.jpg']);
    await press('모두 그대로 두기');
    await press('1장 올리기');
    expect(d.names(YEAR)).toEqual(['10401.jpg', '10402_윤겨울.jpg']);
  });
  it('낱장이라 반을 모르면 한 번 고르고, 누구인지 모르는 사진은 명단에서 찾아 고른다', async () => {
    const d = new Drive();
    await show(d);
    await give(FILES, ['01한여름.jpg', '02윤겨울.jpg', '사진.jpg']);
    expect(btn('장 올리기').disabled).toBe(true);
    await press('1학년 4반 같아요');
    expect(btn('2장 올리기').disabled).toBe(false);
    const box = document.querySelector('input[aria-label="사진.jpg 학생 찾기"]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(box, '배누리');
      box.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await press('10306 배누리');
    await press('3장 올리기');
    expect(d.names(YEAR)).toEqual(['10306_배누리.jpg', '10401_한여름.jpg', '10402_윤겨울.jpg']);
  });
  it('올릴 사진이 없으면 까닭을 말한다(알집 파일)', async () => {
    const d = new Drive();
    await show(d);
    await give(FILES, ['104.egg']);
    expect(text()).toContain('올릴 사진이 없습니다. 104.egg: 앱에서 열 수 없는 압축 형식, zip으로 다시 압축');
  });
  it('올라간 사진 바꾸기·옮기기·지우기, 사진 없는 학생 보기, 명단과 맞지 않는 파일 알림', async () => {
    const d = new Drive();
    ['10401_한여름.jpg', '10402_윤겨울.jpg', '10402_떠난이.jpg'].forEach((n) => d.put(`${ROOT}/${YEAR}/${n}`));
    await show(d);
    expect(text()).toContain('보이지 않는 사진 파일이 1개');
    await press('사진 없는 학생 3명');
    expect(text()).toContain('서나래');
    expect(document.querySelector('[aria-label="10401 한여름 고치기"]')).toBeFalsy();
    await press('10403 서나래 고치기');
    await give('10403 서나래 사진 고르기', ['아무이름.png']);
    expect(d.names(YEAR)).toContain('10403_서나래.jpg');
    await press('반별로 보고 고치기');
    const box = document.querySelector('input[aria-label="올라간 사진 학생 찾기"]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(box, '한여름');
      box.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await press('10401 한여름 고치기');
    await press('이 사진 지우기');
    await press('이 사진 지우기', 1);
    expect(d.names(YEAR)).toEqual(['10402_떠난이.jpg', '10402_윤겨울.jpg', '10403_서나래.jpg']);
  });
  it('사진 폴더가 없으면 파일을 고르기 전에 폴더 이름과 만들 자리를 알리고, 만든 뒤 다시 확인하면 올릴 수 있다', async () => {
    const d = new Drive();
    d.noRoot = true;
    await show(d);
    expect(text()).toContain('사진을 넣을 ‘02. 학생 사진’ 폴더가 없어 아직 올릴 수 없습니다.');
    expect(text()).toContain('SharePoint의 ‘18. 대진고 편의 기능 설정 폴더(관계자 외 손대지 마시오)’ 폴더 안에 ‘02. 학생 사진’ 폴더를 만들고');
    expect(btn('사진·압축 파일 고르기').disabled).toBe(true);
    expect(btn('폴더 고르기').disabled).toBe(true);
    await press('다시 확인');
    expect(text()).toContain('아직 폴더가 보이지 않습니다.');
    d.noRoot = false;
    await press('다시 확인');
    expect(text()).toContain('폴더를 찾았습니다.');
    expect(text()).not.toContain('아직 올릴 수 없습니다');
    expect(btn('사진·압축 파일 고르기').disabled).toBe(false);
  });
  it('고른 뒤에 폴더가 없어져도 고른 사진은 남고, 폴더를 만든 뒤 이어서 올릴 수 있다', async () => {
    const d = new Drive();
    await show(d);
    await give(FOLDER, ['104/01한여름.jpg']);
    d.noRoot = true;
    await press('1장 올리기');
    expect(d.names(YEAR)).toEqual([]);
    expect(text()).toContain('폴더가 없어 아직 올릴 수 없습니다.');
    expect(text()).not.toContain('폴더가 없습니다');
    expect(btn('1장 올리기').disabled).toBe(true);
    d.noRoot = false;
    await press('다시 확인');
    await press('1장 올리기');
    expect(d.names(YEAR)).toEqual(['10401_한여름.jpg']);
  });
  it('학년도를 확실히 모르면 올리기를 막는다', async () => {
    const d = new Drive();
    const data = dataOf();
    data.students.forEach((s) => delete s.email);
    await show(d, data);
    expect(text()).toContain('몇 학년도 것인지 확실하지 않아');
    expect(document.querySelector('input[type="file"]')).toBeFalsy();
  });
  it('새 학년도: 확인할 학생을 확인하면 새 학번으로 옮기고, 지난 폴더는 그대로 둔다', async () => {
    const d = new Drive();
    d.put(`${ROOT}/2025/10102_한여름.jpg`);
    d.put(`${ROOT}/2025/10103_윤겨울.jpg`);
    d.put(`${ROOT}/2025/10104_서나래.jpg`);
    const pairs = [
      { a: '10102', an: '한여름', b: '10401', bn: '한여름' },
      { a: '10103', an: '윤겨울', b: '10402', bn: '윤겨울', ask: true },
      { a: '10104', an: '서나래', b: '10403', bn: '서나래', ask: true }
    ];
    d.put(`${ROOT}/${YEAR}/${CARRY_FILE}`, new TE().encode(JSON.stringify({ v: 1, from: 2025, to: YEAR, at: '', pairs })).buffer as ArrayBuffer);
    await show(d);
    expect(text()).toContain('아직 옮기지 못한 재학생 사진이 1장');
    expect(text()).toContain('지난 학번 10103 → 새 학번 10402');
    await press('이어서 옮기기');
    expect(d.names(YEAR)).toContain('10401_한여름.jpg');
    await press('같은 학생이에요');
    expect(d.names(YEAR)).toContain('10402_윤겨울.jpg');
    await press('아니에요');
    expect(d.names(YEAR)).not.toContain('10403_서나래.jpg');
    expect(text()).not.toContain('같은 학생인지 확인해 주세요');
    expect(d.names(2025).length).toBe(3);
  });
  it('새 학년도에 옮긴 사진을 지우면 아직 옮기지 못한 사진으로 다시 뜨지 않는다', async () => {
    const d = new Drive();
    d.put(`${ROOT}/2025/10102_한여름.jpg`);
    d.put(`${ROOT}/${YEAR}/10401_한여름.jpg`);
    d.put(`${ROOT}/${YEAR}/${CARRY_FILE}`, new TE().encode(JSON.stringify({ v: 1, from: 2025, to: YEAR, at: '', pairs: [{ a: '10102', an: '한여름', b: '10401', bn: '한여름' }] })).buffer as ArrayBuffer);
    await show(d);
    await press('반별로 보고 고치기');
    const box = document.querySelector('input[aria-label="올라간 사진 학생 찾기"]') as HTMLInputElement;
    await act(async () => {
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(box, '한여름');
      box.dispatchEvent(new Event('input', { bubbles: true }));
    });
    await press('10401 한여름 고치기');
    await press('이 사진 지우기');
    await act(async () => (Array.from(document.querySelectorAll('[role="dialog"] button, [role="alertdialog"] button')).filter((b) => b.textContent === '이 사진 지우기')[0] as HTMLButtonElement).click());
    await flush();
    expect(d.names(YEAR)).toEqual([CARRY_FILE]);
    expect(text()).toContain('사진을 지웠습니다');
    expect(text()).not.toContain('아직 옮기지 못한 재학생 사진');
  });
});
